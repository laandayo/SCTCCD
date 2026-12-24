using System.Data;
using System.Printing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;

namespace SCTCCD.Services;

public static class ReportPrintService
{
    public static FlowDocument CreatePrintableFlowDocument(
        GeneratedReportDocument doc,
        double pageWidth,
        double pageHeight,
        PrintLayoutOptions? options = null)
    {
        var opts = options ?? PrintLayoutOptions.CreateDefault(doc);
        double fontSize = Math.Clamp(opts.FontSize, 7.0, 16.0);
        double padH = Math.Clamp(opts.MarginHorizontal, 8.0, 90.0);
        double padV = Math.Clamp(opts.MarginVertical, 8.0, 90.0);
        double cellPadV = Math.Clamp(opts.CellVerticalPadding, 0.5, 12.0);

        var flow = new FlowDocument
        {
            PageWidth = pageWidth,
            PageHeight = pageHeight,
            PagePadding = new Thickness(padH, padV, padH, padV),
            ColumnWidth = double.PositiveInfinity,
            FontFamily = new FontFamily("Times New Roman"),
            FontSize = fontSize,
            Background = Brushes.White,
            Foreground = Brushes.Black
        };

        bool isExamPaper = !string.IsNullOrWhiteSpace(doc.ExamPaperSheetKind);

        // 1. Quốc hiệu & Tên trường 2 cột
        var headerTable = new Table { CellSpacing = 0, Margin = new Thickness(0, 0, 0, 6) };
        headerTable.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });
        headerTable.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });

        var hGroup = new TableRowGroup();
        var hRow = new TableRow();

        var leftPara = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0), LineHeight = 15 };
        leftPara.Inlines.Add(new Run(doc.GoverningBody + "\n") { FontSize = isExamPaper ? 10 : 10.5 });
        leftPara.Inlines.Add(new Run(doc.SchoolName) { FontWeight = FontWeights.Bold, FontSize = isExamPaper ? 10 : 10.5 });
        hRow.Cells.Add(new TableCell(leftPara));

        var rightPara = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0), LineHeight = 15 };
        rightPara.Inlines.Add(new Run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n") { FontWeight = FontWeights.Bold, FontSize = 10.5 });
        rightPara.Inlines.Add(new Run("Độc lập - Tự do - Hạnh phúc")
        {
            FontWeight = FontWeights.Bold,
            FontSize = isExamPaper ? 10.5 : 11,
            TextDecorations = TextDecorations.Underline
        });
        hRow.Cells.Add(new TableCell(rightPara));

        hGroup.Rows.Add(hRow);
        headerTable.RowGroups.Add(hGroup);
        flow.Blocks.Add(headerTable);

        // 2. Tiêu đề biểu mẫu
        var titlePara = new Paragraph(new Run(doc.ReportTitle))
        {
            TextAlignment = TextAlignment.Center,
            FontWeight = FontWeights.Bold,
            FontSize = isExamPaper ? 13.5 : 14,
            Margin = new Thickness(0, isExamPaper ? 4 : 6, 0, isExamPaper ? 2 : 4)
        };
        flow.Blocks.Add(titlePara);

        if (isExamPaper && doc.InfoPairs.Count > 0)
        {
            var infoTable = new Table { CellSpacing = 0, Margin = new Thickness(18, 2, 0, 6) };
            infoTable.Columns.Add(new TableColumn { Width = new GridLength(1.35, GridUnitType.Star) });
            infoTable.Columns.Add(new TableColumn { Width = new GridLength(1.0, GridUnitType.Star) });
            var infoGroup = new TableRowGroup();
            for (int i = 0; i < doc.InfoPairs.Count; i++)
            {
                var (leftText, rightText) = doc.InfoPairs[i];
                var ir = new TableRow();
                ir.Cells.Add(new TableCell(new Paragraph(new Run(leftText))
                {
                    Margin = new Thickness(0, 1.5, 8, 1.5),
                    FontSize = 11,
                    FontWeight = i == 0 ? FontWeights.Bold : FontWeights.Normal
                }));
                ir.Cells.Add(new TableCell(new Paragraph(new Run(rightText))
                {
                    Margin = new Thickness(0, 1.5, 0, 1.5),
                    FontSize = 11,
                    FontStyle = i == 0 ? FontStyles.Italic : FontStyles.Normal
                }));
                infoGroup.Rows.Add(ir);
            }
            infoTable.RowGroups.Add(infoGroup);
            flow.Blocks.Add(infoTable);
        }
        else if (isExamPaper)
        {
            for (int i = 0; i < doc.SubtitleLines.Count; i++)
            {
                var sub = doc.SubtitleLines[i];
                bool isEnglishSubjectLine = doc.ExamPaperSheetKind == ExamPaperExportService.SheetPhieuTongHopEnglish && i == 0;
                bool isItalicLine = sub.Contains("Khóa học", StringComparison.OrdinalIgnoreCase);
                flow.Blocks.Add(new Paragraph(new Run(sub))
                {
                    TextAlignment = TextAlignment.Center,
                    FontWeight = isItalicLine ? FontWeights.Normal : FontWeights.Bold,
                    FontStyle = isItalicLine ? FontStyles.Italic : FontStyles.Normal,
                    FontSize = isEnglishSubjectLine ? 12.5 : 11.5,
                    Margin = new Thickness(0, 1, 0, 1.5)
                });
            }
        }
        else
        {
            foreach (var sub in doc.SubtitleLines)
            {
                flow.Blocks.Add(new Paragraph(new Run(sub))
                {
                    TextAlignment = TextAlignment.Center,
                    FontWeight = FontWeights.SemiBold,
                    FontSize = 11,
                    Margin = new Thickness(0, 1, 0, 2)
                });
            }
        }

        // 3. Bảng dữ liệu có khung viền rõ nét
        var dataTable = new Table
        {
            CellSpacing = 0,
            BorderBrush = Brushes.Black,
            BorderThickness = new Thickness(0.75, 0.75, 0, 0),
            Margin = new Thickness(0, isExamPaper ? 4 : 8, 0, isExamPaper ? 6 : 8)
        };

        int colCount = doc.Table.Columns.Count;
        var visibleCols = Enumerable.Range(0, colCount)
            .Where(c => opts.IsColumnVisible(c))
            .ToList();
        if (visibleCols.Count == 0 && colCount > 0)
            visibleCols.Add(0);

        foreach (int c in visibleCols)
        {
            var colName = doc.Table.Columns[c].ColumnName;
            double weight = opts.GetColumnWeight(c, colName);
            dataTable.Columns.Add(new TableColumn { Width = new GridLength(weight, GridUnitType.Star) });
        }

        var bodyGroup = new TableRowGroup();

        if (isExamPaper)
        {
            BuildExamPaperTableHeaderAndRows(doc, visibleCols, bodyGroup, cellPadV);
        }
        else
        {
            // Header Row
            var thRow = new TableRow { Background = new SolidColorBrush(Color.FromRgb(241, 245, 249)) };
            foreach (int c in visibleCols)
            {
                var p = new Paragraph(new Run(doc.Table.Columns[c].ColumnName))
                {
                    Margin = new Thickness(3, Math.Max(2.0, cellPadV + 1.0), 3, Math.Max(2.0, cellPadV + 1.0)),
                    TextAlignment = TextAlignment.Center,
                    FontWeight = FontWeights.Bold
                };
                thRow.Cells.Add(new TableCell(p)
                {
                    BorderBrush = Brushes.Black,
                    BorderThickness = new Thickness(0, 0, 0.75, 0.75)
                });
            }
            bodyGroup.Rows.Add(thRow);

            // Data Rows
            foreach (DataRow dr in doc.Table.Rows)
            {
                var tr = new TableRow();
                foreach (int c in visibleCols)
                {
                    var val = dr[c]?.ToString() ?? string.Empty;
                    var align = (c == 0 || double.TryParse(val, out _)) ? TextAlignment.Center : TextAlignment.Left;
                    var p = new Paragraph(new Run(val))
                    {
                        Margin = new Thickness(3, cellPadV, 3, cellPadV),
                        TextAlignment = align
                    };
                    tr.Cells.Add(new TableCell(p)
                    {
                        BorderBrush = Brushes.Black,
                        BorderThickness = new Thickness(0, 0, 0.75, 0.75)
                    });
                }
                bodyGroup.Rows.Add(tr);
            }
        }

        dataTable.RowGroups.Add(bodyGroup);
        flow.Blocks.Add(dataTable);

        // 4. Ghi chú & Thống kê cuối bảng
        if (isExamPaper)
        {
            BuildExamPaperFooter(doc, flow);
            return flow;
        }

        foreach (var note in doc.FooterNotes)
        {
            flow.Blocks.Add(new Paragraph(new Run(note))
            {
                Margin = new Thickness(0, 1.5, 0, 1.5),
                FontSize = 10.5
            });
        }

        if (!string.IsNullOrWhiteSpace(doc.SignDateText))
        {
            flow.Blocks.Add(new Paragraph(new Run(doc.SignDateText))
            {
                TextAlignment = TextAlignment.Right,
                FontStyle = FontStyles.Italic,
                Margin = new Thickness(0, 6, 20, 4)
            });
        }

        // 5. Khối chữ ký chân trang
        if (doc.Signatures.Count > 0)
        {
            var sigTable = new Table { CellSpacing = 0, Margin = new Thickness(0, 4, 0, 0) };
            foreach (var _ in doc.Signatures)
                sigTable.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });

            var sGroup = new TableRowGroup();
            var sRow = new TableRow();
            foreach (var sig in doc.Signatures)
            {
                var sp = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0) };
                sp.Inlines.Add(new Run(sig.Title + "\n") { FontWeight = FontWeights.Bold });
                sp.Inlines.Add(new Run(sig.Subtitle + "\n\n\n\n") { FontStyle = FontStyles.Italic, FontSize = 10 });
                if (!string.IsNullOrWhiteSpace(sig.PersonName))
                    sp.Inlines.Add(new Run(sig.PersonName) { FontWeight = FontWeights.Bold });
                sRow.Cells.Add(new TableCell(sp));
            }
            sGroup.Rows.Add(sRow);
            sigTable.RowGroups.Add(sGroup);
            flow.Blocks.Add(sigTable);
        }

        return flow;
    }

    private static void BuildExamPaperTableHeaderAndRows(
        GeneratedReportDocument doc,
        List<int> visibleCols,
        TableRowGroup bodyGroup,
        double cellPadV)
    {
        string ColName(int idx) => doc.Table.Columns[idx].ColumnName;

        bool hasGroupedScore =
            visibleCols.Zip(visibleCols.Skip(1), (a, b) => (ColName(a), ColName(b)))
                .Any(p => (p.Item1 == "Điểm (Số)" && p.Item2 == "Điểm (Chữ)") ||
                          (p.Item1 == "Viết" && p.Item2 == "Vấn đáp"));

        var thRow1 = new TableRow { Background = Brushes.White };
        var thRow2 = new TableRow { Background = Brushes.White };

        int i = 0;
        while (i < visibleCols.Count)
        {
            int c = visibleCols[i];
            string name = ColName(c);
            string? nextName = i + 1 < visibleCols.Count ? ColName(visibleCols[i + 1]) : null;

            // Gộp cột "Họ đệm" + "Tên" -> "Họ và tên"
            if (name == "Họ đệm" && nextName == "Tên")
            {
                var cell = MakeHeaderCell("Họ và tên", cellPadV, colSpan: 2, rowSpan: hasGroupedScore ? 2 : 1);
                thRow1.Cells.Add(cell);
                i += 2;
                continue;
            }

            // Gộp nhóm "Điểm" -> "Số" | "Chữ"
            if (name == "Điểm (Số)" && nextName == "Điểm (Chữ)")
            {
                thRow1.Cells.Add(MakeHeaderCell("Điểm", cellPadV, colSpan: 2, rowSpan: 1));
                thRow2.Cells.Add(MakeHeaderCell("Số", cellPadV, colSpan: 1, rowSpan: 1));
                thRow2.Cells.Add(MakeHeaderCell("Chữ", cellPadV, colSpan: 1, rowSpan: 1));
                i += 2;
                continue;
            }

            // Gộp nhóm "Điểm" -> "Viết" | "Vấn đáp"
            if (name == "Viết" && nextName == "Vấn đáp")
            {
                thRow1.Cells.Add(MakeHeaderCell("Điểm", cellPadV, colSpan: 2, rowSpan: 1));
                thRow2.Cells.Add(MakeHeaderCell("Viết", cellPadV, colSpan: 1, rowSpan: 1));
                thRow2.Cells.Add(MakeHeaderCell("Vấn đáp", cellPadV, colSpan: 1, rowSpan: 1));
                i += 2;
                continue;
            }

            thRow1.Cells.Add(MakeHeaderCell(name, cellPadV, colSpan: 1, rowSpan: hasGroupedScore ? 2 : 1));
            i++;
        }

        bodyGroup.Rows.Add(thRow1);
        if (hasGroupedScore)
            bodyGroup.Rows.Add(thRow2);

        // Xác định vị trí cặp Họ đệm - Tên liền nhau để bỏ kẻ dọc giữa hai ô (y hệt file Excel)
        int firstNameColIdx = -1;
        int lastNameColIdx = -1;
        for (int k = 0; k < visibleCols.Count - 1; k++)
        {
            if (ColName(visibleCols[k]) == "Họ đệm" && ColName(visibleCols[k + 1]) == "Tên")
            {
                firstNameColIdx = visibleCols[k];
                lastNameColIdx = visibleCols[k + 1];
                break;
            }
        }

        foreach (DataRow dr in doc.Table.Rows)
        {
            var tr = new TableRow();
            foreach (int c in visibleCols)
            {
                var name = ColName(c);
                var val = dr[c]?.ToString() ?? string.Empty;
                bool center = name is "TT" or "STT" or "SBD" or "Mã số HS, SV" or "Mã số HS,SV" or "Ngày sinh" or "Năm sinh";
                var rightThickness = c == firstNameColIdx ? 0.0 : 0.75;
                var leftPad = c == lastNameColIdx ? 2.0 : 3.0;
                var p = new Paragraph(new Run(val))
                {
                    Margin = new Thickness(leftPad, cellPadV, 3, cellPadV),
                    TextAlignment = center ? TextAlignment.Center : TextAlignment.Left
                };
                tr.Cells.Add(new TableCell(p)
                {
                    BorderBrush = Brushes.Black,
                    BorderThickness = new Thickness(0, 0, rightThickness, 0.75)
                });
            }
            bodyGroup.Rows.Add(tr);
        }
    }

    private static TableCell MakeHeaderCell(string text, double cellPadV, int colSpan, int rowSpan)
    {
        var p = new Paragraph(new Run(text))
        {
            Margin = new Thickness(2.5, Math.Max(2.0, cellPadV), 2.5, Math.Max(2.0, cellPadV)),
            TextAlignment = TextAlignment.Center,
            FontWeight = FontWeights.Bold,
            FontSize = 10.5
        };
        return new TableCell(p)
        {
            ColumnSpan = colSpan,
            RowSpan = rowSpan,
            BorderBrush = Brushes.Black,
            BorderThickness = new Thickness(0, 0, 0.75, 0.75)
        };
    }

    private static void BuildExamPaperFooter(GeneratedReportDocument doc, FlowDocument flow)
    {
        var kind = doc.ExamPaperSheetKind;
        for (int i = 0; i < doc.FooterNotes.Count; i++)
        {
            var note = doc.FooterNotes[i];
            bool isHeading = note.TrimStart().StartsWith("Ghi chú:", StringComparison.OrdinalIgnoreCase) &&
                             kind == ExamPaperExportService.SheetDsLyThuyet;
            bool isChuyHeading = note.Trim() == "Chú ý:";
            bool isSummaryFormula = kind is ExamPaperExportService.SheetTongKetLt or ExamPaperExportService.SheetTongKetThucHanh && i > 0;
            bool isEnglishTotal = kind == ExamPaperExportService.SheetPhieuTongHopEnglish;

            flow.Blocks.Add(new Paragraph(new Run(note))
            {
                Margin = new Thickness(0, 1.5, 0, 1.5),
                FontSize = isSummaryFormula ? 10.5 : 11,
                FontWeight = (isHeading || isChuyHeading) ? FontWeights.Bold : FontWeights.Normal,
                FontStyle = (isHeading || isChuyHeading || isSummaryFormula || isEnglishTotal) ? FontStyles.Italic : FontStyles.Normal
            });
        }

        if (kind == ExamPaperExportService.SheetDsLyThuyet)
        {
            var sigTable = new Table { CellSpacing = 0, Margin = new Thickness(0, 10, 0, 0) };
            sigTable.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });
            sigTable.Columns.Add(new TableColumn { Width = new GridLength(1.1, GridUnitType.Star) });
            var sg = new TableRowGroup();
            var sr = new TableRow();

            var left = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0) };
            left.Inlines.Add(new Run("PHÒNG ĐÀO TẠO\n\n\n\n") { FontWeight = FontWeights.Bold, FontSize = 11 });
            var headName = doc.Signatures.FirstOrDefault()?.PersonName ?? "Hoàng Bích Thủy";
            left.Inlines.Add(new Run(headName) { FontWeight = FontWeights.Bold, FontSize = 11 });
            sr.Cells.Add(new TableCell(left));

            var right = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0) };
            right.Inlines.Add(new Run("CÁN BỘ COI THI\n") { FontWeight = FontWeights.Bold, FontSize = 11 });
            right.Inlines.Add(new Run("1                              2") { FontStyle = FontStyles.Italic, FontSize = 10.5 });
            sr.Cells.Add(new TableCell(right));

            sg.Rows.Add(sr);
            sigTable.RowGroups.Add(sg);
            flow.Blocks.Add(sigTable);
            return;
        }

        if (kind is ExamPaperExportService.SheetDsThiThucHanh or ExamPaperExportService.SheetDsHsEnglish)
        {
            var sig1 = new Table { CellSpacing = 0, Margin = new Thickness(0, 10, 0, 0) };
            sig1.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });
            sig1.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });
            var g1 = new TableRowGroup();
            var r1 = new TableRow();
            r1.Cells.Add(new TableCell(new Paragraph(new Run("Cán bộ coi thi thứ 1\n\n\n")) { TextAlignment = TextAlignment.Center, FontWeight = FontWeights.Bold, Margin = new Thickness(0) }));
            r1.Cells.Add(new TableCell(new Paragraph(new Run("Cán bộ coi thi thứ 2\n\n\n")) { TextAlignment = TextAlignment.Center, FontWeight = FontWeights.Bold, Margin = new Thickness(0) }));
            g1.Rows.Add(r1);
            if (doc.SecondarySignatureRow.Count >= 2)
            {
                var r2 = new TableRow();
                r2.Cells.Add(new TableCell(new Paragraph(new Run(doc.SecondarySignatureRow[0] + "\n\n\n")) { TextAlignment = TextAlignment.Center, FontWeight = FontWeights.Bold, Margin = new Thickness(0) }));
                r2.Cells.Add(new TableCell(new Paragraph(new Run(doc.SecondarySignatureRow[1] + "\n\n\n")) { TextAlignment = TextAlignment.Center, FontWeight = FontWeights.Bold, Margin = new Thickness(0) }));
                g1.Rows.Add(r2);
            }
            sig1.RowGroups.Add(g1);
            flow.Blocks.Add(sig1);

            if (!string.IsNullOrWhiteSpace(doc.SignDateText))
            {
                flow.Blocks.Add(new Paragraph(new Run(doc.SignDateText))
                {
                    TextAlignment = TextAlignment.Right,
                    FontStyle = FontStyles.Italic,
                    Margin = new Thickness(0, 8, 24, 2)
                });
            }

            if (!string.IsNullOrWhiteSpace(doc.RightAlignedFinalSignature))
            {
                flow.Blocks.Add(new Paragraph(new Run(doc.RightAlignedFinalSignature))
                {
                    TextAlignment = TextAlignment.Right,
                    FontWeight = FontWeights.Bold,
                    Margin = new Thickness(0, 0, 56, 0)
                });
            }
            return;
        }

        if (kind == ExamPaperExportService.SheetPhieuTongHopEnglish && !string.IsNullOrWhiteSpace(doc.SignDateText))
        {
            flow.Blocks.Add(new Paragraph(new Run(doc.SignDateText))
            {
                TextAlignment = TextAlignment.Right,
                FontStyle = FontStyles.Italic,
                Margin = new Thickness(0, 8, 20, 4)
            });
        }

        if (doc.Signatures.Count > 0)
        {
            var sigTable = new Table { CellSpacing = 0, Margin = new Thickness(0, 8, 0, 0) };
            foreach (var _ in doc.Signatures)
                sigTable.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });

            var sGroup = new TableRowGroup();
            var sRow = new TableRow();
            foreach (var sig in doc.Signatures)
            {
                var sp = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0) };
                sp.Inlines.Add(new Run(sig.Title + "\n") { FontWeight = FontWeights.Bold, FontSize = 11 });
                if (!string.IsNullOrWhiteSpace(sig.Subtitle))
                    sp.Inlines.Add(new Run(sig.Subtitle + "\n\n\n\n") { FontStyle = FontStyles.Italic, FontSize = 10 });
                else
                    sp.Inlines.Add(new Run("\n\n\n\n"));
                if (!string.IsNullOrWhiteSpace(sig.PersonName))
                    sp.Inlines.Add(new Run(sig.PersonName) { FontWeight = FontWeights.Bold });
                sRow.Cells.Add(new TableCell(sp));
            }
            sGroup.Rows.Add(sRow);
            sigTable.RowGroups.Add(sGroup);
            flow.Blocks.Add(sigTable);
        }
    }

    public static bool PrintReportInteractive(
        GeneratedReportDocument doc,
        string jobDescription,
        PrintLayoutOptions? options = null)
    {
        var opts = options ?? PrintLayoutOptions.CreateDefault(doc);
        bool isLandscape = opts.IsLandscape;

        var dlg = new PrintDialog();
        if (dlg.ShowDialog() != true)
            return false;

        try
        {
            if (dlg.PrintTicket is not null)
            {
                dlg.PrintTicket.PageOrientation = isLandscape
                    ? PageOrientation.Landscape
                    : PageOrientation.Portrait;
            }
        }
        catch
        {
            // Một số driver máy in ảo hạn chế gán trực tiếp PrintTicket
        }

        double width = isLandscape ? Math.Max(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight) : Math.Min(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight);
        double height = isLandscape ? Math.Min(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight) : Math.Max(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight);
        if (width <= 0) width = isLandscape ? 1122 : 793;
        if (height <= 0) height = isLandscape ? 793 : 1122;

        var flow = CreatePrintableFlowDocument(doc, width, height, opts);
        IDocumentPaginatorSource idp = flow;
        dlg.PrintDocument(idp.DocumentPaginator, jobDescription);
        return true;
    }
}
