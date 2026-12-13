using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public partial class BuiltInReportsPage : UserControl
{
    private readonly AppShellController _shell;
    private GeneratedReportDocument? _currentDoc;
    private bool _suppressEvents;

    public BuiltInReportsPage(AppShellController shell)
    {
        _shell = shell;
        _suppressEvents = true;
        InitializeComponent();
        TemplateList.ItemsSource = BuiltInReportEngine.Catalog;
        TemplateList.SelectedIndex = 0;
        _suppressEvents = false;

        _shell.WorkspaceChanged += (_, _) => SyncSubjectsAndRefresh();
        SyncSubjectsAndRefresh();
    }

    private void SyncSubjectsAndRefresh()
    {
        _suppressEvents = true;
        var sc = _shell.SelectedClass;
        ReportSubjectCombo.ItemsSource = sc?.Subjects;
        ReportSubjectCombo.SelectedItem = _shell.SelectedSubject ?? sc?.Subjects.FirstOrDefault();
        _suppressEvents = false;

        RefreshPreview();
    }

    private void RefreshPreview()
    {
        var sc = _shell.SelectedClass;
        if (sc is null || TemplateList.SelectedItem is not BuiltInTemplateDescriptor tpl)
        {
            PreviewDataGrid.ItemsSource = null;
            return;
        }

        var sub = ReportSubjectCombo.SelectedItem as SubjectModule ?? _shell.SelectedSubject;
        var sem = (SemesterFilterCombo.SelectedItem as ComboBoxItem)?.Content?.ToString();

        _currentDoc = BuiltInReportEngine.BuildDocument(tpl.Kind, sc, sub, sem, _shell.SettingsService.Current);
        PreviewTitleText.Text = _currentDoc.ReportTitle;
        PreviewSubtitleText.Text = string.Join(Environment.NewLine, _currentDoc.SubtitleLines);
        PreviewDataGrid.ItemsSource = _currentDoc.Table.DefaultView;
        PreviewFooterText.Text = string.Join("   •   ", _currentDoc.FooterNotes);
    }

    private void OnTemplateSelected(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        RefreshPreview();
    }

    private void OnFilterChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        RefreshPreview();
    }

    private void OnReportSubjectChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        if (ReportSubjectCombo.SelectedItem is SubjectModule sub)
            _shell.SelectedSubject = sub;
        RefreshPreview();
    }

    private void OnExportSingleExcelClick(object sender, RoutedEventArgs e)
    {
        var sc = _shell.SelectedClass;
        if (sc is null || TemplateList.SelectedItem is not BuiltInTemplateDescriptor tpl) return;

        var sub = ReportSubjectCombo.SelectedItem as SubjectModule ?? _shell.SelectedSubject;
        var sem = (SemesterFilterCombo.SelectedItem as ComboBoxItem)?.Content?.ToString();

        var dlg = new SaveFileDialog
        {
            Title = $"Xuất biểu mẫu: {tpl.Title}",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"{tpl.Kind}_{sc.ClassCode}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() == true)
        {
            BuiltInReportEngine.ExportToExcel(tpl.Kind, sc, sub, sem, _shell.SettingsService.Current, dlg.FileName);
            _shell.StatusText = $"Đã xuất biểu mẫu Excel: {dlg.FileName}";
        }
    }

    private void OnExportMultiSemesterSummaryClick(object sender, RoutedEventArgs e)
    {
        var sc = _shell.SelectedClass;
        if (sc is null) return;

        var dlg = new ExportSemesterSummaryDialog(sc, _shell.SettingsService.Current)
        {
            Owner = Window.GetWindow(this)
        };
        if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.ExportedFilePath))
        {
            _shell.StatusText = $"Đã xuất Bảng tổng hợp {dlg.ExportedSemesterCount} học kỳ ra: {dlg.ExportedFilePath}";
        }
    }

    private void OnExportFullWorkbookClick(object sender, RoutedEventArgs e)
    {
        var sc = _shell.SelectedClass;
        if (sc is null) return;

        var sem = (SemesterFilterCombo.SelectedItem as ComboBoxItem)?.Content?.ToString();
        var dlg = new SaveFileDialog
        {
            Title = "Xuất Trọn Bộ Sổ Điểm Tổng Hợp Nhiều Sheet (Chuẩn File 2)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"SoDiemTongHop_File2_{sc.ClassCode}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() == true)
        {
            _shell.SetBusy("Đang tạo sổ điểm Excel tổng hợp 10 Sheet...");
            BuiltInReportEngine.ExportAllInOneWorkbookFile2(sc, sem, _shell.SettingsService.Current, dlg.FileName);
            _shell.ClearBusy($"Đã xuất sổ điểm tổng hợp 10 Sheet ra: {dlg.FileName}");
        }
    }

    private void OnPreviewPrintClick(object sender, RoutedEventArgs e)
    {
        RefreshPreview();
        if (_currentDoc is null) return;
        var win = new PrintPreviewWindow(_currentDoc) { Owner = Window.GetWindow(this) };
        win.ShowDialog();
    }

    private void OnDirectPrintClick(object sender, RoutedEventArgs e)
    {
        RefreshPreview();
        if (_currentDoc is null) return;
        if (ReportPrintService.PrintReportInteractive(_currentDoc, _currentDoc.ReportTitle))
        {
            _shell.StatusText = $"Đã gửi lệnh in '{_currentDoc.ReportTitle}'.";
        }
    }
}
