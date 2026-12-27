using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using SCTCCD.Services;

namespace SCTCCD.Views.Dialogs;

public sealed class SelectableExcelSheetItem : INotifyPropertyChanged
{
    private readonly Action _onChanged;
    private bool _isSelected;

    public ExcelSheetInfo Info { get; }

    public SelectableExcelSheetItem(ExcelSheetInfo info, Action onChanged)
    {
        Info = info;
        _isSelected = info.IsSelectedByDefault;
        _onChanged = onChanged;
    }

    public bool IsSelected
    {
        get => _isSelected;
        set
        {
            if (_isSelected == value) return;
            _isSelected = value;
            OnPropertyChanged();
            _onChanged();
        }
    }

    public string SheetName => Info.SheetName;
    public string FileName => Info.FileName;
    public string FilePath => Info.FilePath;
    public string RowHint => Info.UsedRowCount > 0 ? $"{Info.UsedRowCount} dòng" : "Trống";

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class ExcelSheetPickerDialog : Window
{
    private readonly ObservableCollection<SelectableExcelSheetItem> _items = [];

    public Dictionary<string, HashSet<string>> SelectedSheetsByFile { get; private set; } = new(StringComparer.OrdinalIgnoreCase);

    public ExcelSheetPickerDialog(IReadOnlyList<ExcelSheetInfo> sheets)
    {
        InitializeComponent();
        foreach (var sheet in sheets)
            _items.Add(new SelectableExcelSheetItem(sheet, UpdateSummary));

        SheetGrid.ItemsSource = _items;
        UpdateSummary();
    }

    private void UpdateSummary()
    {
        int selected = _items.Count(i => i.IsSelected);
        SummaryText.Text = $"Đã chọn {selected}/{_items.Count} sheet";
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _items) item.IsSelected = true;
        UpdateSummary();
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _items) item.IsSelected = false;
        UpdateSummary();
    }

    private void OnConfirmClick(object sender, RoutedEventArgs e)
    {
        if (!_items.Any(i => i.IsSelected))
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất 1 sheet để import.", "Chưa chọn sheet", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var map = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in _items)
        {
            if (!map.TryGetValue(item.FilePath, out var set))
            {
                set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                map[item.FilePath] = set;
            }
            if (item.IsSelected)
                set.Add(item.SheetName);
        }

        SelectedSheetsByFile = map;
        DialogResult = true;
        Close();
    }

    private void OnCancelClick(object sender, RoutedEventArgs e) => DialogResult = false;
}
