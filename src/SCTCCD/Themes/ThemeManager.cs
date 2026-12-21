using System.Windows;

namespace SCTCCD.Themes;

public static class ThemeManager
{
    public static string CurrentTheme { get; private set; } = "Light";
    public static bool IsInspectModeTheme { get; private set; } = true;

    public static void ApplyTheme(string? themeName, bool? inspectMode = null)
    {
        var normalized = string.Equals(themeName, "Dark", StringComparison.OrdinalIgnoreCase) ? "Dark" : "Light";
        CurrentTheme = normalized;

        if (inspectMode.HasValue)
            IsInspectModeTheme = inspectMode.Value;

        var app = Application.Current;
        if (app is null) return;

        var fileName = IsInspectModeTheme
            ? $"Inspect{normalized}Theme.xaml"
            : $"{normalized}Theme.xaml";

        var uri = new Uri($"pack://application:,,,/Themes/{fileName}", UriKind.Absolute);
        var newDict = new ResourceDictionary { Source = uri };

        var dicts = app.Resources.MergedDictionaries;
        var existing = dicts.FirstOrDefault(d =>
            d.Source is not null &&
            (d.Source.OriginalString.Contains("LightTheme.xaml", StringComparison.OrdinalIgnoreCase) ||
             d.Source.OriginalString.Contains("DarkTheme.xaml", StringComparison.OrdinalIgnoreCase) ||
             d.Source.OriginalString.Contains("InspectLightTheme.xaml", StringComparison.OrdinalIgnoreCase) ||
             d.Source.OriginalString.Contains("InspectDarkTheme.xaml", StringComparison.OrdinalIgnoreCase)));

        if (existing is not null)
        {
            var idx = dicts.IndexOf(existing);
            dicts[idx] = newDict;
        }
        else
        {
            dicts.Insert(0, newDict);
        }
    }
}
