using System.Windows;
using SCTCCD.Services;
using SCTCCD.Settings;
using SCTCCD.Themes;
using SCTCCD.ViewModels;
using SCTCCD.Views;

namespace SCTCCD;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        DispatcherUnhandledException += (_, args) =>
        {
            MessageBox.Show(
                $"Đã xảy ra sự cố thao tác giao diện:\n{args.Exception.Message}",
                AppMetadata.AppName,
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            args.Handled = true;
        };

        var settingsService = new AppSettingsService();
        var settings = settingsService.Load();

        var storageService = new WorkspaceStorageService();
        var shellController = new AppShellController(settingsService, storageService);
        ThemeManager.ApplyTheme(settings.Theme, inspectMode: shellController.IsInspectMode);

        if (settings.SkipIntroAnimation)
        {
            OpenMainWindow(shellController);
            return;
        }

        ShutdownMode = ShutdownMode.OnExplicitShutdown;
        var splash = new IntroSplashWindow();
        splash.IntroCompleted += (_, _) =>
        {
            OpenMainWindow(shellController);
            splash.Close();
        };
        splash.Show();
    }

    private void OpenMainWindow(AppShellController shellController)
    {
        var mainWindow = new MainWindow(shellController);
        Current.MainWindow = mainWindow;
        ShutdownMode = ShutdownMode.OnMainWindowClose;
        mainWindow.Show();
    }
}
