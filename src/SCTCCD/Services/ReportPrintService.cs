using System.Data;
using System.Printing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;

namespace SCTCCD.Services;

public static class ReportPrintService
{
    public static FlowDocument CreatePrintableFlowDocument(GeneratedReportDocument doc, double pageWidth, double pageHeight)
    {
        var flow = new FlowDocument
        {
            PageWidth = pageWidth,
            PageHeight = pageHeight,
            PagePadding = new Thickness(34, 28, 34, 28),
            ColumnWidth = double.PositiveInfinity,
            FontFamily = new FontFamily("Times New Roman"),
            FontSize = doc.Table.Columns.Count > 12 ? 9.5 : 11,
            Background = Brushes.White,
            Foreground = Brushes.Black
        };

        // 1. Quốc hiệu & Tên trường 2 cột
        var headerTable = new Table { CellSpacing = 0, Margin = new Thickness(0, 0, 0, 8) };
        headerTable.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });
        headerTable.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });

        var hGroup = new TableRowGroup();
        var hRow = new TableRow();

        var leftPara = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0) };
        leftPara.Inlines.Add(new Run(doc.GoverningBody + "\n") { FontSize = 10.5 });
        leftPara.Inlines.Add(new Run(doc.SchoolName) { FontWeight = FontWeights.Bold, FontSize = 10.5 });
        hRow.Cells.Add(new TableCell(leftPara));

        var rightPara = new Paragraph { TextAlignment = TextAlignment.Center, Margin = new Thickness(0) };
        rightPara.Inlines.Add(new Run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n") { FontWeight = FontWeights.Bold, FontSize = 10.5 });
        rightPara.Inlines.Add(new Run("Độc lập - Tự do - Hạnh phúc")
        {
            FontWeight = FontWeights.Bold,
            FontSize = 11,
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
            FontSize = 14,
            Margin = new Thickness(0, 6, 0, 4)
        };
        flow.Blocks.Add(titlePara);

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

        // 3. Bảng dữ liệu có khung viền rõ nét
        var dataTable = new Table
        {
            CellSpacing = 0,
            BorderBrush = Brushes.Black,
            BorderThickness = new Thickness(0.75, 0.75, 0, 0),
            Margin = new Thickness(0, 8, 0, 8)
        };

        int colCount = doc.Table.Columns.Count;
        for (int c = 0; c < colCount; c++)
        {
            var colName = doc.Table.Columns[c].ColumnName;
            double weight = 1.0;
            if (colName is "TT" or "STT" or "SBD" or "GT") weight = 0.55;
            else if (colName.Contains("Hộ khẩu", StringComparison.OrdinalIgnoreCase) || colName.Contains("Điều kiện", StringComparison.OrdinalIgnoreCase)) weight = 2.1;
            else if (colName.Contains("Họ", StringComparison.OrdinalIgnoreCase) || colName.Contains("Mã", StringComparison.OrdinalIgnoreCase)) weight = 1.45;
            dataTable.Columns.Add(new TableColumn { Width = new GridLength(weight, GridUnitType.Star) });
        }

        var bodyGroup = new TableRowGroup();

        // Header Row
        var thRow = new TableRow { Background = new SolidColorBrush(Color.FromRgb(241, 245, 249)) };
        for (int c = 0; c < colCount; c++)
        {
            var p = new Paragraph(new Run(doc.Table.Columns[c].ColumnName))
            {
                Margin = new Thickness(3, 4, 3, 4),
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
            for (int c = 0; c < colCount; c++)
            {
                var val = dr[c]?.ToString() ?? string.Empty;
                var align = (c == 0 || double.TryParse(val, out _)) ? TextAlignment.Center : TextAlignment.Left;
                var p = new Paragraph(new Run(val))
                {
                    Margin = new Thickness(3, 2.5, 3, 2.5),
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

        dataTable.RowGroups.Add(bodyGroup);
        flow.Blocks.Add(dataTable);

        // 4. Ghi chú & Thống kê cuối bảng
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

    public static bool PrintReportInteractive(GeneratedReportDocument doc, string jobDescription)
    {
        var dlg = new PrintDialog();
        if (dlg.ShowDialog() != true)
            return false;

        try
        {
            if (dlg.PrintTicket is not null)
            {
                dlg.PrintTicket.PageOrientation = doc.IsLandscape
                    ? PageOrientation.Landscape
                    : PageOrientation.Portrait;
            }
        }
        catch
        {
            // Một số driver máy in ảo hạn chế gán trực tiếp PrintTicket
        }

        double width = doc.IsLandscape ? Math.Max(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight) : Math.Min(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight);
        double height = doc.IsLandscape ? Math.Min(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight) : Math.Max(dlg.PrintableAreaWidth, dlg.PrintableAreaHeight);
        if (width <= 0) width = doc.IsLandscape ? 1122 : 793;
        if (height <= 0) height = doc.IsLandscape ? 793 : 1122;

        var flow = CreatePrintableFlowDocument(doc, width, height);
        IDocumentPaginatorSource idp = flow;
        dlg.PrintDocument(idp.DocumentPaginator, jobDescription);
        return true;
    }
}
