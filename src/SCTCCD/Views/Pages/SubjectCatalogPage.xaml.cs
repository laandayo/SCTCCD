using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Pages;

public sealed class SubjectCatalogRowViewModel : INotifyPropertyChanged
{
    public SubjectCatalogItem Model { get; }

    private int _index;
    public int Index
    {
        get => _index;
        set { _index = value; OnPropertyChanged(); }
    }

    public string SubjectCode
    {
        get => Model.SubjectCode;
        set { Model.SubjectCode = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string Name
    {
        get => Model.Name;
        set { Model.Name = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string CreditsText
    {
        get => Model.Credits.ToString("0.#", CultureInfo.InvariantCulture);
        set
        {
            if (double.TryParse((value ?? string.Empty).Trim().Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var cr) && cr > 0)
            {
                Model.Credits = cr;
            }
            OnPropertyChanged();
        }
    }

    public bool ExcludeFromSummary
    {
        get => Model.ExcludeFromSummary;
        set { Model.ExcludeFromSummary = value; OnPropertyChanged(); }
    }

    public string Note
    {
        get => Model.Note;
        set { Model.Note = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public SubjectCatalogRowViewModel(int index, SubjectCatalogItem model)
    {
        _index = index;
        Model = model;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class SubjectCatalogPage : UserControl
{
    private readonly AppShellController _shell;
    private readonly ObservableCollection<SubjectCatalogRowViewModel> _rows = [];
    private bool _suppressEvents;

    public SubjectCatalogPage(AppShellController shell)
    {
        _shell = shell;
        _suppressEvents = true;
        InitializeComponent();
        _suppressEvents = false;

        CatalogGrid.ItemsSource = _rows;
        _shell.WorkspaceChanged += (_, _) => RefreshGrid();
        _shell.InspectModeChanged += (_, _) => ApplyInspectMode();
        RefreshGrid();
        ApplyInspectMode();
    }

    private void ApplyInspectMode()
    {
        CatalogGrid.IsReadOnly = _shell.IsInspectMode;
    }

    private void RefreshGrid()
    {
        var kw = CatalogSearchBox?.Text?.Trim() ?? string.Empty;
        var filtered = string.IsNullOrWhiteSpace(kw)
            ? _shell.Workspace.SubjectCatalog
            : _shell.Workspace.SubjectCatalog.Where(c =>
                c.SubjectCode.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                c.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                c.Note.Contains(kw, StringComparison.OrdinalIgnoreCase)).ToList();

        _rows.Clear();
        int idx = 1;
        foreach (var item in filtered)
            _rows.Add(new SubjectCatalogRowViewModel(idx++, item));

        if (CatalogStatusText is not null)
        {
            CatalogStatusText.Text = _shell.Workspace.SubjectCatalog.Count == 0
                ? "Chưa có môn nào trong Danh mục. Hãy nhấn '📥 Nhập Excel Danh Mục' để nạp bảng Mã môn - Tên môn - ĐVHT của trường!"
                : $"Đang hiển thị {_rows.Count}/{_shell.Workspace.SubjectCatalog.Count} môn học chuẩn trong Danh mục (tự động nhận diện tên & tín chỉ khi Bulk Import).";
        }
    }

    private void OnSearchTextChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressEvents) return;
        RefreshGrid();
    }

    private void OnImportCatalogExcelClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("nhập danh mục môn học")) return;
        var dlg = new OpenFileDialog
        {
            Title = "Chọn file Excel Danh mục Môn học (có cột Mã môn, Tên môn, ĐVHT / Tín chỉ)",
            Filter = "Tệp bảng tính Excel & CSV (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Tất cả tệp (*.*)|*.*"
        };
        if (dlg.ShowDialog() != true) return;

        try
        {
            var (added, updated) = SubjectCatalogService.ImportCatalogFromExcel(_shell.Workspace, dlg.FileName);
            _shell.SaveSubjectCatalog();
            RefreshGrid();
            MessageBox.Show(
                $"Đã nhập Danh mục Môn học từ tệp Excel!\n• Thêm mới: +{added} môn\n• Cập nhật: {updated} môn\n• Tổng danh mục hiện có: {_shell.Workspace.SubjectCatalog.Count} môn.",
                "Nhập Danh mục Môn học",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Lỗi khi đọc file Danh mục Môn học: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnAddCatalogItemClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("thêm môn vào danh mục")) return;
        var newItem = new SubjectCatalogItem
        {
            SubjectCode = $"MH{_shell.Workspace.SubjectCatalog.Count + 1:D2}",
            Name = "Môn học chuẩn mới",
            Credits = 3
        };
        _shell.Workspace.SubjectCatalog.Add(newItem);
        _shell.SaveSubjectCatalog();
        RefreshGrid();
        var vm = _rows.FirstOrDefault(r => r.Model == newItem);
        if (vm is not null)
        {
            CatalogGrid.SelectedItem = vm;
            CatalogGrid.ScrollIntoView(vm);
        }
    }

    private void OnSaveCatalogClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("lưu danh mục môn học")) return;
        _shell.SaveSubjectCatalog();
        MessageBox.Show("Đã lưu Danh mục Môn học thành công!", "Danh mục Môn học", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OnApplyToCurrentClassClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("khớp danh mục vào lớp")) return;
        var sc = _shell.SelectedClass;
        if (sc is null)
        {
            MessageBox.Show("Vui lòng chọn lớp học ở thanh trên cùng trước.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        int matched = SubjectCatalogService.ApplyCatalogToClassSubjects(sc, _shell.Workspace.SubjectCatalog);
        _shell.SaveWorkspace();
        MessageBox.Show(
            $"Đã đối chiếu Danh mục Môn học cho lớp '{sc.Name}': cập nhật Tên chuẩn, Mã môn & Tín chỉ cho {matched}/{sc.Subjects.Count} môn học.",
            "Khớp danh mục thành công",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void OnExportCatalogExcelClick(object sender, RoutedEventArgs e)
    {
        if (_shell.Workspace.SubjectCatalog.Count == 0)
        {
            MessageBox.Show("Danh mục đang trống, chưa có môn nào để xuất Excel.", "Xuất Excel", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new SaveFileDialog
        {
            Title = "Xuất Danh mục Môn học chuẩn",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"DanhMucMonHoc_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() != true) return;

        SubjectCatalogService.ExportCatalogToExcel(_shell.Workspace.SubjectCatalog, dlg.FileName);
        _shell.StatusText = $"Đã xuất Danh mục Môn học ra: {dlg.FileName}";
    }

    private void OnDeleteSelectedClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa môn trong danh mục")) return;
        if (CatalogGrid.SelectedItem is not SubjectCatalogRowViewModel vm) return;
        _shell.Workspace.SubjectCatalog.Remove(vm.Model);
        _shell.SaveSubjectCatalog();
        RefreshGrid();
    }

    private void OnCatalogCellEditEnding(object sender, DataGridCellEditEndingEventArgs e)
    {
        Dispatcher.BeginInvoke(() => _shell.SaveSubjectCatalog());
    }

    private void OnCatalogCheckboxChanged(object sender, RoutedEventArgs e)
    {
        if (_suppressEvents) return;
        if (sender is CheckBox cb && cb.IsLoaded)
            Dispatcher.BeginInvoke(() => _shell.SaveSubjectCatalog());
    }
}
