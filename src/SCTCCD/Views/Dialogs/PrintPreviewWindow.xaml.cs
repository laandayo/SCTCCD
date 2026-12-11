using System.Windows;
using SCTCCD.Services;

namespace SCTCCD.Views.Dialogs;

public partial class PrintPreviewWindow : Window
{
    private readonly GeneratedReportDocument _report;

    public PrintPreviewWindow(GeneratedReportDocument report)
    {
        InitializeComponent();
        _report = report;

        DocTitleText.Text = report.ReportTitle;
        OrientationHintText.Text = report.IsLandscape
            ? "Khổ trang chuẩn: A4 Ngang (Landscape) — Tự động dàn trang khi in ra giấy hoặc Microsoft Print to PDF"
            : "Khổ trang chuẩn: A4 Dọc (Portrait) — Tự động dàn trang khi in ra giấy hoặc Microsoft Print to PDF";

        double w = report.IsLandscape ? 1122 : 793;
        double h = report.IsLandscape ? 793 : 1122;
        DocViewer.Document = ReportPrintService.CreatePrintableFlowDocument(report, w, h);
    }

    private void OnPrintClick(object sender, RoutedEventArgs e)
    {
        if (ReportPrintService.PrintReportInteractive(_report, _report.ReportTitle))
        {
            MessageBox.Show(this, "Đã gửi lệnh in biểu mẫu thành công!", "In biểu mẫu", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
