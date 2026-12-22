using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Threading;
using SCTCCD.Services;

namespace SCTCCD.Views.Dialogs;

public sealed class PrintColumnConfigItem : INotifyPropertyChanged
{
    private readonly Action _onChanged;
    private double _weight;
    private bool _isVisible;

    public int ColumnIndex { get; }
    public string ColumnName { get; }

    public double Weight
    {
        get => _weight;
        set
        {
            var clamped = Math.Clamp(Math.Round(value, 2), 0.3, 5.0);
            if (Math.Abs(_weight - clamped) < 0.001) return;
            _weight = clamped;
            OnPropertyChanged();
            OnPropertyChanged(nameof(WeightLabel));
            _onChanged();
        }
    }

    public string WeightLabel => $"{_weight.ToString("0.0", CultureInfo.InvariantCulture)}x";

    public bool IsVisible
    {
        get => _isVisible;
        set
        {
            if (_isVisible == value) return;
            _isVisible = value;
            OnPropertyChanged();
            _onChanged();
        }
    }

    public PrintColumnConfigItem(int columnIndex, string columnName, double weight, bool isVisible, Action onChanged)
    {
        ColumnIndex = columnIndex;
        ColumnName = columnName;
        _weight = weight;
        _isVisible = isVisible;
        _onChanged = onChanged;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class PrintPreviewWindow : Window
{
    private readonly GeneratedReportDocument _report;
    private readonly PrintLayoutOptions _layoutOptions;
    private readonly ObservableCollection<PrintColumnConfigItem> _columnConfigs = [];
    private readonly DispatcherTimer _refreshTimer;
    private bool _suppressUiEvents;
    private bool _isOptionsVisible = true;

    public PrintPreviewWindow(GeneratedReportDocument report)
    {
        InitializeComponent();
        _report = report;
        _layoutOptions = PrintLayoutOptions.CreateDefault(report);

        _refreshTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(70) };
        _refreshTimer.Tick += (_, _) =>
        {
            _refreshTimer.Stop();
            RebuildDocumentPreview();
        };

        DocTitleText.Text = report.ReportTitle;
        ColumnsItemsControl.ItemsSource = _columnConfigs;

        SyncUiFromOptions();
        RebuildDocumentPreview();
    }

    private void SyncUiFromOptions()
    {
        _suppressUiEvents = true;
        PortraitRadio.IsChecked = !_layoutOptions.IsLandscape;
        LandscapeRadio.IsChecked = _layoutOptions.IsLandscape;

        FontSizeSlider.Value = _layoutOptions.FontSize;
        MarginHSlider.Value = _layoutOptions.MarginHorizontal;
        MarginVSlider.Value = _layoutOptions.MarginVertical;
        CellPadSlider.Value = _layoutOptions.CellVerticalPadding;
        UpdateSliderLabels();

        _columnConfigs.Clear();
        for (int c = 0; c < _report.Table.Columns.Count; c++)
        {
            var colName = _report.Table.Columns[c].ColumnName;
            var weight = _layoutOptions.GetColumnWeight(c, colName);
            var visible = _layoutOptions.IsColumnVisible(c);
            _columnConfigs.Add(new PrintColumnConfigItem(c, colName, weight, visible, OnColumnConfigChanged));
        }
        _suppressUiEvents = false;
    }

    private void UpdateSliderLabels()
    {
        FontSizeValueText.Text = $"{_layoutOptions.FontSize.ToString("0.#", CultureInfo.InvariantCulture)} pt";
        MarginHValueText.Text = $"{_layoutOptions.MarginHorizontal:0} px";
        MarginVValueText.Text = $"{_layoutOptions.MarginVertical:0} px";
        CellPadValueText.Text = $"{_layoutOptions.CellVerticalPadding.ToString("0.#", CultureInfo.InvariantCulture)} px";
    }

    private void SchedulePreviewRefresh()
    {
        if (_suppressUiEvents) return;
        _refreshTimer.Stop();
        _refreshTimer.Start();
    }

    private void OnOrientationChanged(object sender, RoutedEventArgs e)
    {
        if (_suppressUiEvents || _layoutOptions is null) return;
        _layoutOptions.IsLandscape = LandscapeRadio.IsChecked == true;
        SchedulePreviewRefresh();
    }

    private void OnLayoutSliderChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        if (_suppressUiEvents || _layoutOptions is null) return;
        _layoutOptions.FontSize = FontSizeSlider.Value;
        _layoutOptions.MarginHorizontal = MarginHSlider.Value;
        _layoutOptions.MarginVertical = MarginVSlider.Value;
        _layoutOptions.CellVerticalPadding = CellPadSlider.Value;
        UpdateSliderLabels();
        SchedulePreviewRefresh();
    }

    private void OnColumnConfigChanged()
    {
        if (_suppressUiEvents) return;
        foreach (var item in _columnConfigs)
        {
            _layoutOptions.ColumnWeights[item.ColumnIndex] = item.Weight;
            _layoutOptions.ColumnVisible[item.ColumnIndex] = item.IsVisible;
        }
        SchedulePreviewRefresh();
    }

    private void OnEqualizeColumnsClick(object sender, RoutedEventArgs e)
    {
        _layoutOptions.EqualizeColumnWeights(_report.Table.Columns.Count);
        _suppressUiEvents = true;
        foreach (var item in _columnConfigs)
            item.Weight = 1.0;
        _suppressUiEvents = false;
        RebuildDocumentPreview();
    }

    private void OnResetDefaultsClick(object sender, RoutedEventArgs e)
    {
        _layoutOptions.ResetToDefaults(_report);
        SyncUiFromOptions();
        RebuildDocumentPreview();
    }

    private void OnToggleOptionsPanelClick(object sender, RoutedEventArgs e)
    {
        _isOptionsVisible = !_isOptionsVisible;
        OptionsColumn.Width = _isOptionsVisible ? new GridLength(310) : new GridLength(0);
        OptionsPanelBorder.Visibility = _isOptionsVisible ? Visibility.Visible : Visibility.Collapsed;
    }

    private void RebuildDocumentPreview()
    {
        bool landscape = _layoutOptions.IsLandscape;
        OrientationHintText.Text = landscape
            ? $"Khổ trang: A4 Ngang (Landscape) • Cỡ chữ {_layoutOptions.FontSize:0.#} pt • Lề {_layoutOptions.MarginHorizontal:0}/{_layoutOptions.MarginVertical:0} px"
            : $"Khổ trang: A4 Dọc (Portrait) • Cỡ chữ {_layoutOptions.FontSize:0.#} pt • Lề {_layoutOptions.MarginHorizontal:0}/{_layoutOptions.MarginVertical:0} px";

        double w = landscape ? 1122 : 793;
        double h = landscape ? 793 : 1122;
        DocViewer.Document = ReportPrintService.CreatePrintableFlowDocument(_report, w, h, _layoutOptions);
    }

    private void OnPrintClick(object sender, RoutedEventArgs e)
    {
        if (ReportPrintService.PrintReportInteractive(_report, _report.ReportTitle, _layoutOptions))
        {
            MessageBox.Show(this, "Đã gửi lệnh in biểu mẫu thành công!", "In biểu mẫu", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
