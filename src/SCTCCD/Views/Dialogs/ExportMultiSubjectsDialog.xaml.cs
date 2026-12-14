using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;

namespace SCTCCD.Views.Dialogs;

public sealed class SelectableSubjectItem : INotifyPropertyChanged
{
    private bool _isSelected = true;

    public SubjectModule Subject { get; }
    public string SubjectCode => Subject.SubjectCode;
    public string Name => Subject.Name;
    public string Semester => Subject.Semester;
    public int GradedCount => Subject.Grades.Count(g => g.TestAverage.HasValue || g.Exam1.HasValue || g.Summary1.HasValue);

    public bool IsSelected
    {
        get => _isSelected;
        set { _isSelected = value; OnPropertyChanged(); }
    }

    public SelectableSubjectItem(SubjectModule subject)
    {
        Subject = subject;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class ExportMultiSubjectsDialog : Window
{
    private readonly SchoolClass _schoolClass;
    private readonly IReadOnlyList<CustomTemplateDefinition> _customTemplates;
    private readonly AppSettings _settings;
    private readonly ObservableCollection<SelectableSubjectItem> _items = [];

    public string? ExportedFilePath { get; private set; }
    public int ExportedSubjectCount { get; private set; }

    public ExportMultiSubjectsDialog(
        SchoolClass schoolClass,
        IReadOnlyList<CustomTemplateDefinition> customTemplates,
        AppSettings settings)
    {
        _schoolClass = schoolClass;
        _customTemplates = customTemplates;
        _settings = settings;

        InitializeComponent();

        ClassSubtitleText.Text = $"Lớp: {schoolClass.Name} ({schoolClass.Students.Count} học viên • {schoolClass.Subjects.Count} môn học)";
        foreach (var sub in schoolClass.Subjects)
        {
            _items.Add(new SelectableSubjectItem(sub));
        }
        SubjectsCheckGrid.ItemsSource = _items;

        CustomTemplateCombo.ItemsSource = _customTemplates;
        if (_customTemplates.Count > 0)
            CustomTemplateCombo.SelectedIndex = 0;
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _items) item.IsSelected = true;
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _items) item.IsSelected = false;
    }

    private void OnLayoutChanged(object sender, SelectionChangedEventArgs e)
    {
        if (CustomTemplateCombo is null) return;
        CustomTemplateCombo.Visibility = SheetLayoutCombo.SelectedIndex == 4
            ? Visibility.Visible
            : Visibility.Collapsed;
    }

    private void OnConfirmExportClick(object sender, RoutedEventArgs e)
    {
        var chosenSubjects = _items.Where(x => x.IsSelected).Select(x => x.Subject).ToList();
        if (chosenSubjects.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 môn học để xuất!", "Chưa chọn môn", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var layout = (MultiSubjectSheetLayout)Math.Clamp(SheetLayoutCombo.SelectedIndex, 0, 4);
        CustomTemplateDefinition? customTpl = null;
        if (layout == MultiSubjectSheetLayout.UserCustomTemplate)
        {
            customTpl = CustomTemplateCombo.SelectedItem as CustomTemplateDefinition;
            if (customTpl is null)
            {
                MessageBox.Show(this, "Chưa có mẫu Excel tùy biến nào được chọn.", "Thiếu mẫu tùy biến", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
        }

        var shortCode = !string.IsNullOrWhiteSpace(_schoolClass.ClassCode)
            ? _schoolClass.ClassCode
            : ExcelImportService.BuildClassAcronym(_schoolClass.Name);

        var dlg = new SaveFileDialog
        {
            Title = $"Xuất danh sách điểm {chosenSubjects.Count} môn vào chung 1 file Excel",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"DanhSachDiem_{shortCode}_{chosenSubjects.Count}Mon_{DateTime.Now:yyyyMMdd}.xlsx"
        };

        if (dlg.ShowDialog(this) != true)
            return;

        try
        {
            ExcelImportService.ExportMultipleSubjectsToSingleExcel(
                _schoolClass,
                chosenSubjects,
                dlg.FileName,
                _settings,
                layout,
                customTpl,
                includeStudentRosterSheet: IncludeRosterCheck.IsChecked == true,
                includeSemesterSummarySheet: IncludeSummaryCheck.IsChecked == true,
                includeCourseTotalTkSheet: IncludeCourseTotalTkCheck.IsChecked == true);

            ExportedFilePath = dlg.FileName;
            ExportedSubjectCount = chosenSubjects.Count;
            DialogResult = true;
            Close();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi khi xuất tệp Excel: {ex.Message}", "Lỗi xuất Excel", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnCancelClick(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
