using System.Windows;

namespace SCTCCD.Themes;

public static class ThemeManager
{
    public static string CurrentTheme { get; private set; } = "Light";

    public static void ApplyTheme(string? themeName)
    {
        var normalized = string.Equals(themeName, "Dark", StringComparison.OrdinalIgnoreCase) ? "Dark" : "Light";
        CurrentTheme = normalized;

        var app = Application.Current;
        if (app is null) return;

        var uri = new Uri($"pack://application:,,,/Themes/{normalized}Theme.xaml", UriKind.Absolute);
        var newDict = new ResourceDictionary { Source = uri };

        var dicts = app.Resources.MergedDictionaries;
        var existing = dicts.FirstOrDefault(d =>
            d.Source is not null &&
            (d.Source.OriginalString.Contains("LightTheme.xaml", StringComparison.OrdinalIgnoreCase) ||
             d.Source.OriginalString.Contains("DarkTheme.xaml", StringComparison.OrdinalIgnoreCase)));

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
