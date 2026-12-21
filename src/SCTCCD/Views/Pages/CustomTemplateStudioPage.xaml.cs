using System.Collections.ObjectModel;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using ClosedXML.Excel;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public partial class CustomTemplateStudioPage : UserControl
{
    private readonly AppShellController _shell;
    private CustomTemplateDefinition? _activeTemplate;
    private readonly ObservableCollection<ColumnFieldMapping> _colMappings = [];
    private readonly ObservableCollection<CellPlaceholderMapping> _cellMappings = [];
    private bool _suppressEvents;

    public CustomTemplateStudioPage(AppShellController shell)
    {
        _shell = shell;
        _suppressEvents = true;
        InitializeComponent();
        _suppressEvents = false;

        NewColFieldCombo.ItemsSource = FieldCatalog.StudentFields;
        NewColFieldCombo.SelectedIndex = 0;

        PlaceholderHintCombo.ItemsSource = FieldCatalog.DocumentPlaceholders
            .Select(p => $"{p.Tag} — {p.Description}")
            .ToList();

        ColumnMappingsGrid.ItemsSource = _colMappings;
        CellMappingsGrid.ItemsSource = _cellMappings;

        _shell.WorkspaceChanged += (_, _) => RefreshTemplateLibrary();
        EnsureStarterCustomTemplateIfEmpty();
        RefreshTemplateLibrary();
    }

    private void EnsureStarterCustomTemplateIfEmpty()
    {
        if (_shell.Workspace.CustomTemplates.Count > 0) return;

        // Tạo sẵn 1 mẫu Excel tùy biến mẫu trong bộ nhớ để người dùng có thể bấm thử ngay hoặc chỉnh sửa!
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add("MauTuyBien");
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        ws.Cell("A1").Value = "{{SchoolName}}";
        ws.Cell("A1").Style.Font.Bold = true;
        ws.Cell("A3").Value = "BẢNG TỔNG HỢP ĐIỂM & THÔNG TIN HỌC SINH (MẪU TÙY BIẾN)";
        ws.Cell("A3").Style.Font.Bold = true;
        ws.Cell("A3").Style.Font.FontSize = 13;
        ws.Range("A3:I3").Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell("A4").Value = "Lớp: {{ClassName}} — Môn: {{SubjectName}} ({{Credits}} tín chỉ)";
        ws.Range("A4:I4").Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        string[] headers = ["STT", "Mã SV", "Họ và tên", "Ngày sinh", "Điện thoại", "TBKT", "Điểm thi", "Tổng kết", "ĐK Dự thi"];
        for (int i = 0; i < headers.Length; i++)
        {
            var hc = ws.Cell(6, i + 1);
            hc.Value = headers[i];
            hc.Style.Font.Bold = true;
            hc.Style.Fill.BackgroundColor = XLColor.FromHtml("#DBEAFE");
            hc.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            hc.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            var dc = ws.Cell(7, i + 1);
            dc.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        }

        ws.Cell("G9").Value = "{{TodayDateLine}}";
        ws.Cell("G10").Value = "GIẢNG VIÊN PHỤ TRÁCH";
        ws.Cell("G10").Style.Font.Bold = true;
        ws.Columns(1, 9).AdjustToContents();

        using var ms = new MemoryStream();
        wb.SaveAs(ms);

        var starter = new CustomTemplateDefinition
        {
            Name = "Mẫu tùy biến minh họa (Hồ sơ + Điểm môn)",
            SourceExcelFileName = "MauMinhHoa_TuyBien.xlsx",
            TemplateFileBase64 = Convert.ToBase64String(ms.ToArray()),
            TargetSheetName = "MauTuyBien",
            DataStartRow = 7,
            ExistingSampleRowCount = 1,
            InsertRowsPreservingFooter = true,
            ColumnMappings =
            [
                new() { ColumnLetter = "A", FieldKey = "STT", HeaderLabel = "STT" },
                new() { ColumnLetter = "B", FieldKey = "StudentCode", HeaderLabel = "Mã SV" },
                new() { ColumnLetter = "C", FieldKey = "FullName", HeaderLabel = "Họ và tên" },
                new() { ColumnLetter = "D", FieldKey = "BirthDate", HeaderLabel = "Ngày sinh" },
                new() { ColumnLetter = "E", FieldKey = "Phone", HeaderLabel = "Điện thoại" },
                new() { ColumnLetter = "F", FieldKey = "TestAverage", HeaderLabel = "TBKT" },
                new() { ColumnLetter = "G", FieldKey = "Exam1", HeaderLabel = "Điểm thi" },
                new() { ColumnLetter = "H", FieldKey = "Summary1", HeaderLabel = "Tổng kết" },
                new() { ColumnLetter = "I", FieldKey = "Eligibility", HeaderLabel = "ĐK Dự thi" }
            ]
        };

        _shell.Workspace.CustomTemplates.Add(starter);
        _shell.StorageService.Save(_shell.Workspace);
    }

    private void RefreshTemplateLibrary()
    {
        _suppressEvents = true;
        SavedTemplatesList.ItemsSource = null;
        SavedTemplatesList.ItemsSource = _shell.Workspace.CustomTemplates;
        if (_activeTemplate is null || !_shell.Workspace.CustomTemplates.Contains(_activeTemplate))
            _activeTemplate = _shell.Workspace.CustomTemplates.FirstOrDefault();
        SavedTemplatesList.SelectedItem = _activeTemplate;
        _suppressEvents = false;

        LoadTemplateIntoEditor(_activeTemplate);
    }

    private void LoadTemplateIntoEditor(CustomTemplateDefinition? tpl)
    {
        _activeTemplate = tpl;
        _colMappings.Clear();
        _cellMappings.Clear();

        if (tpl is null)
        {
            TplNameBox.Text = string.Empty;
            RawExcelGrid.ItemsSource = null;
            PopulatedPreviewGrid.ItemsSource = null;
            return;
        }

        _suppressEvents = true;
        TplNameBox.Text = tpl.Name;
        TplStartRowBox.Text = tpl.DataStartRow.ToString();
        TplExistingRowsBox.Text = tpl.ExistingSampleRowCount.ToString();
        TplInsertRowsCheck.IsChecked = tpl.InsertRowsPreservingFooter;

        var sheets = CustomTemplateEngine.GetTemplateSheetNames(tpl);
        TplSheetCombo.ItemsSource = sheets;
        TplSheetCombo.SelectedItem = sheets.Contains(tpl.TargetSheetName) ? tpl.TargetSheetName : sheets.FirstOrDefault();

        foreach (ComboBoxItem item in TplFilterModeCombo.Items)
        {
            if (string.Equals(item.Tag?.ToString(), tpl.StudentFilterMode, StringComparison.OrdinalIgnoreCase))
            {
                TplFilterModeCombo.SelectedItem = item;
                break;
            }
        }

        foreach (var cm in tpl.ColumnMappings) _colMappings.Add(cm);
        foreach (var cellM in tpl.CellMappings) _cellMappings.Add(cellM);
        _suppressEvents = false;

        RefreshStudioGrids();
    }

    private void CommitEditorFieldsToActiveTemplate()
    {
        if (_activeTemplate is null) return;
        _activeTemplate.Name = string.IsNullOrWhiteSpace(TplNameBox.Text) ? "Mẫu tùy biến" : TplNameBox.Text.Trim();
        if (TplSheetCombo.SelectedItem is string sName)
            _activeTemplate.TargetSheetName = sName;
        if (int.TryParse(TplStartRowBox.Text.Trim(), out var sr) && sr >= 1)
            _activeTemplate.DataStartRow = sr;
        if (int.TryParse(TplExistingRowsBox.Text.Trim(), out var er) && er >= 1)
            _activeTemplate.ExistingSampleRowCount = er;
        _activeTemplate.InsertRowsPreservingFooter = TplInsertRowsCheck.IsChecked == true;
        _activeTemplate.StudentFilterMode = (TplFilterModeCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "All";

        _activeTemplate.ColumnMappings = _colMappings.ToList();
        _activeTemplate.CellMappings = _cellMappings.ToList();
    }

    private void RefreshStudioGrids()
    {
        if (_activeTemplate is null) return;
        RawExcelGrid.ItemsSource = CustomTemplateEngine.InspectRawTemplateGrid(_activeTemplate).DefaultView;

        if (_shell.SelectedClass is not null)
        {
            var dt = CustomTemplateEngine.GeneratePopulatedPreviewTable(
                _activeTemplate,
                _shell.SelectedClass,
                _shell.SelectedSubject,
                _shell.SelectedSubject?.Semester,
                _shell.SettingsService.Current);
            PopulatedPreviewGrid.ItemsSource = dt.DefaultView;
        }
    }

    private void OnImportTemplateExcelClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("nhập file mẫu Excel")) return;
        var dlg = new OpenFileDialog
        {
            Title = "Chọn tệp Excel kiểu mẫu cần tùy biến (.xlsx; .xls; .csv)",
            Filter = "Tệp Excel & CSV (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Tất cả (*.*)|*.*"
        };
        if (dlg.ShowDialog() != true) return;

        try
        {
            var created = CustomTemplateEngine.CreateFromExcelFile(dlg.FileName);
            _shell.Workspace.CustomTemplates.Add(created);
            _activeTemplate = created;
            _shell.SaveWorkspace();
            RefreshTemplateLibrary();
            _shell.StatusText = $"Đã nhập mẫu '{created.Name}' (tự động nhận diện dòng {created.DataStartRow} & {created.ColumnMappings.Count} cột).";
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Không thể nạp file mẫu: {ex.Message}", "Lỗi nạp mẫu", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnSavedTemplateSelected(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        if (SavedTemplatesList.SelectedItem is CustomTemplateDefinition tpl)
            LoadTemplateIntoEditor(tpl);
    }

    private void OnSheetChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents || _activeTemplate is null) return;
        if (TplSheetCombo.SelectedItem is string sName)
        {
            _activeTemplate.TargetSheetName = sName;
            RefreshStudioGrids();
        }
    }

    private void OnAddColumnMappingClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("thêm ánh xạ cột")) return;
        var col = NewColLetterBox.Text.Trim().ToUpperInvariant();
        if (string.IsNullOrWhiteSpace(col) || NewColFieldCombo.SelectedItem is not BindableFieldDescriptor field)
            return;

        var existing = _colMappings.FirstOrDefault(x => x.ColumnLetter.Equals(col, StringComparison.OrdinalIgnoreCase));
        if (existing is not null) _colMappings.Remove(existing);

        _colMappings.Add(new ColumnFieldMapping
        {
            ColumnLetter = col,
            FieldKey = field.Key,
            HeaderLabel = string.IsNullOrWhiteSpace(NewColLabelBox.Text) ? field.DisplayName : NewColLabelBox.Text.Trim()
        });

        // Tự nhảy chữ cái cột kế tiếp (A -> B -> C...) cho tiện thao tác liên tiếp!
        int nextNum = XLHelper.GetColumnNumberFromLetter(col) + 1;
        NewColLetterBox.Text = XLHelper.GetColumnLetterFromNumber(nextNum);
        NewColLabelBox.Clear();

        CommitEditorFieldsToActiveTemplate();
        RefreshStudioGrids();
    }

    private void OnRemoveColumnMappingClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa ánh xạ cột")) return;
        if (ColumnMappingsGrid.SelectedItem is ColumnFieldMapping cm)
        {
            _colMappings.Remove(cm);
            CommitEditorFieldsToActiveTemplate();
            RefreshStudioGrids();
        }
    }

    private void OnAddCellMappingClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("thêm ánh xạ ô")) return;
        var addr = NewCellAddrBox.Text.Trim().ToUpperInvariant();
        if (string.IsNullOrWhiteSpace(addr)) return;

        var existing = _cellMappings.FirstOrDefault(x => x.CellAddress.Equals(addr, StringComparison.OrdinalIgnoreCase));
        if (existing is not null) _cellMappings.Remove(existing);

        _cellMappings.Add(new CellPlaceholderMapping
        {
            CellAddress = addr,
            TemplateText = NewCellExprBox.Text
        });

        CommitEditorFieldsToActiveTemplate();
    }

    private void OnRemoveCellMappingClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa ánh xạ ô")) return;
        if (CellMappingsGrid.SelectedItem is CellPlaceholderMapping cellM)
        {
            _cellMappings.Remove(cellM);
            CommitEditorFieldsToActiveTemplate();
        }
    }

    private void OnInsertPlaceholderTag(object sender, SelectionChangedEventArgs e)
    {
        if (PlaceholderHintCombo.SelectedItem is string text)
        {
            var tag = text.Split('—')[0].Trim();
            NewCellExprBox.Text += (NewCellExprBox.Text.Length > 0 ? " " : "") + tag;
        }
    }

    private void OnStudioTabChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents || _activeTemplate is null) return;
        CommitEditorFieldsToActiveTemplate();
        RefreshStudioGrids();
    }

    private void OnSaveTemplateClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("lưu mẫu tùy biến")) return;
        if (_activeTemplate is null) return;
        CommitEditorFieldsToActiveTemplate();
        _shell.SaveWorkspace();
        SavedTemplatesList.Items.Refresh();
        RefreshStudioGrids();
        MessageBox.Show($"Đã lưu mẫu '{_activeTemplate.Name}' vào thư viện phần mềm để tái sử dụng cho mọi khóa học sau!",
            "Lưu mẫu thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OnExportCustomExcelClick(object sender, RoutedEventArgs e)
    {
        if (_activeTemplate is null || _shell.SelectedClass is null) return;
        CommitEditorFieldsToActiveTemplate();
        _shell.SaveWorkspace();

        var dlg = new SaveFileDialog
        {
            Title = $"Xuất dữ liệu khóa ra mẫu: {_activeTemplate.Name}",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"{_activeTemplate.Name}_{_shell.SelectedClass.ClassCode}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() == true)
        {
            CustomTemplateEngine.ExportPopulatedExcel(
                _activeTemplate,
                _shell.SelectedClass,
                _shell.SelectedSubject,
                _shell.SelectedSubject?.Semester,
                _shell.SettingsService.Current,
                dlg.FileName);
            _shell.StatusText = $"Đã xuất dữ liệu lên mẫu tùy biến: {dlg.FileName}";
        }
    }

    private void OnPrintCustomTemplateClick(object sender, RoutedEventArgs e)
    {
        if (_activeTemplate is null || _shell.SelectedClass is null) return;
        CommitEditorFieldsToActiveTemplate();

        var dt = CustomTemplateEngine.GeneratePopulatedPreviewTable(
            _activeTemplate,
            _shell.SelectedClass,
            _shell.SelectedSubject,
            _shell.SelectedSubject?.Semester,
            _shell.SettingsService.Current);

        // Chỉnh tên cột gọn gàng khi in
        foreach (System.Data.DataColumn col in dt.Columns)
        {
            var idx = col.ColumnName.IndexOf(':');
            if (idx > 0 && idx + 1 < col.ColumnName.Length)
            {
                var cleanName = col.ColumnName[(idx + 1)..].Trim();
                if (!dt.Columns.Contains(cleanName))
                    col.ColumnName = cleanName;
            }
        }

        var cfg = _shell.SettingsService.Current;
        var now = DateTime.Now;
        var doc = new GeneratedReportDocument
        {
            GoverningBody = cfg.GoverningBody,
            SchoolName = cfg.SchoolName,
            ReportTitle = _activeTemplate.Name.ToUpperInvariant(),
            SubtitleLines =
            [
                $"Lớp: {_shell.SelectedClass.Name}   |   Môn học/Mô đun: {_shell.SelectedSubject?.Name ?? "Tổng hợp"}"
            ],
            Table = dt,
            FooterNotes = [$"Tổng số danh sách: {dt.Rows.Count} học sinh/sinh viên."],
            SignDateText = $"{cfg.ProvinceName}, ngày {now:dd} tháng {now:MM} năm {now:yyyy}",
            Signatures =
            [
                new("NGƯỜI LẬP BIỂU", "(Ký, ghi rõ họ tên)", cfg.CompilerName),
                new("PHỤ TRÁCH ĐƠN VỊ", "(Ký, ghi rõ họ tên)", cfg.DepartmentHeadName)
            ],
            IsLandscape = dt.Columns.Count > 8
        };

        var preview = new PrintPreviewWindow(doc) { Owner = Window.GetWindow(this) };
        preview.ShowDialog();
    }

    private void OnExportTemplateJsonClick(object sender, RoutedEventArgs e)
    {
        if (_activeTemplate is null) return;
        CommitEditorFieldsToActiveTemplate();
        var dlg = new SaveFileDialog
        {
            Title = "Xuất gói mẫu tùy biến chia sẻ (.sctpl.json)",
            Filter = "Gói mẫu SCTCCD (*.sctpl.json)|*.sctpl.json",
            FileName = $"{_activeTemplate.Name}.sctpl.json"
        };
        if (dlg.ShowDialog() == true)
        {
            var json = JsonSerializer.Serialize(_activeTemplate, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(dlg.FileName, json);
            _shell.StatusText = $"Đã xuất gói mẫu chia sẻ: {dlg.FileName}";
        }
    }

    private void OnImportTemplateJsonClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("nhập gói mẫu JSON")) return;
        var dlg = new OpenFileDialog
        {
            Title = "Nhập gói mẫu tùy biến (.sctpl.json)",
            Filter = "Gói mẫu SCTCCD (*.sctpl.json;*.json)|*.sctpl.json;*.json"
        };
        if (dlg.ShowDialog() == true)
        {
            var json = File.ReadAllText(dlg.FileName);
            var parsed = JsonSerializer.Deserialize<CustomTemplateDefinition>(json);
            if (parsed is not null)
            {
                parsed.Id = Guid.NewGuid().ToString("N");
                _shell.Workspace.CustomTemplates.Add(parsed);
                _activeTemplate = parsed;
                _shell.SaveWorkspace();
                RefreshTemplateLibrary();
            }
        }
    }

    private void OnDeleteTemplateClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa mẫu tùy biến")) return;
        if (_activeTemplate is null) return;
        if (MessageBox.Show($"Xóa mẫu '{_activeTemplate.Name}' khỏi thư viện?", "Xác nhận", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        _shell.Workspace.CustomTemplates.Remove(_activeTemplate);
        _activeTemplate = _shell.Workspace.CustomTemplates.FirstOrDefault();
        _shell.SaveWorkspace();
        RefreshTemplateLibrary();
    }
}
