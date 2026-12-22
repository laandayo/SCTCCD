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
