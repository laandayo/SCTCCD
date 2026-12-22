namespace SCTCCD.Services;

/// <summary>
/// Tùy chọn bố cục trang in A4 (hướng giấy, cỡ chữ, lề, giãn dòng, độ rộng &amp; ẩn/hiện từng cột).
/// </summary>
public sealed class PrintLayoutOptions
{
    public bool IsLandscape { get; set; }
    public double FontSize { get; set; } = 10.5;
    public double MarginHorizontal { get; set; } = 34;
    public double MarginVertical { get; set; } = 28;
    public double CellVerticalPadding { get; set; } = 2.5;
    public Dictionary<int, double> ColumnWeights { get; set; } = new();
    public Dictionary<int, bool> ColumnVisible { get; set; } = new();

    public static double GetDefaultColumnWeight(string colName)
    {
        if (colName is "TT" or "STT" or "SBD" or "GT" or "TC") return 0.55;
        if (colName.Contains("Hộ khẩu", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Điều kiện", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Tên môn", StringComparison.OrdinalIgnoreCase))
            return 2.1;
        if (colName.Contains("Họ", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Mã", StringComparison.OrdinalIgnoreCase))
            return 1.45;
        return 1.0;
    }

    public static PrintLayoutOptions CreateDefault(GeneratedReportDocument doc)
    {
        var opts = new PrintLayoutOptions();
        opts.ResetToDefaults(doc);
        return opts;
    }

    public void ResetToDefaults(GeneratedReportDocument doc)
    {
        int colCount = doc.Table.Columns.Count;
        IsLandscape = doc.IsLandscape;
        FontSize = colCount > 12 ? 9.5 : 11.0;
        MarginHorizontal = 34;
        MarginVertical = 28;
        CellVerticalPadding = 2.5;

        ColumnWeights.Clear();
        ColumnVisible.Clear();
        for (int c = 0; c < colCount; c++)
        {
            ColumnWeights[c] = GetDefaultColumnWeight(doc.Table.Columns[c].ColumnName);
            ColumnVisible[c] = true;
        }
    }

    public void EqualizeColumnWeights(int columnCount)
    {
        for (int c = 0; c < columnCount; c++)
            ColumnWeights[c] = 1.0;
    }

    public double GetColumnWeight(int colIndex, string colName)
        => ColumnWeights.TryGetValue(colIndex, out var w) && w > 0.1
            ? w
            : GetDefaultColumnWeight(colName);

    public bool IsColumnVisible(int colIndex)
        => !ColumnVisible.TryGetValue(colIndex, out var vis) || vis;
}
