using System.ComponentModel;
using System.Runtime.CompilerServices;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;

namespace SCTCCD.ViewModels;

public sealed class AppShellController : INotifyPropertyChanged
{
    public AppSettingsService SettingsService { get; }
    public WorkspaceStorageService StorageService { get; }
    public ExcelImportService ImportService { get; } = new();
    public GitHubUpdateService UpdateService { get; } = new();

    public CohortWorkspace Workspace { get; private set; }

    private SchoolClass? _selectedClass;
    public SchoolClass? SelectedClass
    {
        get => _selectedClass;
        set
        {
            if (_selectedClass == value) return;
            _selectedClass = value;
            OnPropertyChanged();
            SelectedSubject = _selectedClass?.Subjects.FirstOrDefault();
            WorkspaceChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    private SubjectModule? _selectedSubject;
    public SubjectModule? SelectedSubject
    {
        get => _selectedSubject;
        set
        {
            if (_selectedSubject == value) return;
            _selectedSubject = value;
            OnPropertyChanged();
            WorkspaceChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    private string _statusText = "Sẵn sàng.";
    public string StatusText
    {
        get => _statusText;
        set { _statusText = value; OnPropertyChanged(); }
    }

    private bool _isBusy;
    public bool IsBusy
    {
        get => _isBusy;
        set { _isBusy = value; OnPropertyChanged(); }
    }

    private bool _isProgressIndeterminate;
    public bool IsProgressIndeterminate
    {
        get => _isProgressIndeterminate;
        set { _isProgressIndeterminate = value; OnPropertyChanged(); }
    }

    private double _progressValue;
    public double ProgressValue
    {
        get => _progressValue;
        set { _progressValue = value; OnPropertyChanged(); }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    public event EventHandler? WorkspaceChanged;
    public event Action<string>? NavigateRequested;

    public AppShellController(AppSettingsService settingsService, WorkspaceStorageService storageService)
    {
        SettingsService = settingsService;
        StorageService = storageService;

        var customPath = SettingsService.Current.LastWorkspacePath;
        Workspace = StorageService.Load(!string.IsNullOrWhiteSpace(customPath) ? customPath : null);

        // Nếu mở lần đầu chưa có dữ liệu, nạp sẵn bộ dữ liệu mẫu thực tế để người dùng trải nghiệm ngay
        if (Workspace.Classes.Count == 0)
        {
            SampleDataSeeder.SeedRealisticCohortData(Workspace);
            StorageService.Save(Workspace);
        }

        _selectedClass = Workspace.Classes.FirstOrDefault();
        _selectedSubject = _selectedClass?.Subjects.FirstOrDefault();
    }

    public void SaveWorkspace()
    {
        var customPath = SettingsService.Current.LastWorkspacePath;
        StorageService.Save(Workspace, !string.IsNullOrWhiteSpace(customPath) ? customPath : null);
        StatusText = $"Đã lưu dữ liệu lúc {DateTime.Now:HH:mm:ss} ({Workspace.Classes.Count} lớp, {Workspace.Classes.Sum(c => c.Students.Count)} HS).";
        NotifyWorkspaceMutated();
    }

    public void ReplaceWorkspace(CohortWorkspace newWorkspace, string? newPath = null)
    {
        Workspace = newWorkspace;
        if (!string.IsNullOrWhiteSpace(newPath))
        {
            SettingsService.Current.LastWorkspacePath = newPath;
            SettingsService.Save();
        }
        _selectedClass = Workspace.Classes.FirstOrDefault();
        _selectedSubject = _selectedClass?.Subjects.FirstOrDefault();
        OnPropertyChanged(nameof(SelectedClass));
        OnPropertyChanged(nameof(SelectedSubject));
        NotifyWorkspaceMutated();
    }

    public void NotifyWorkspaceMutated()
    {
        if (_selectedClass is null || !Workspace.Classes.Contains(_selectedClass))
            _selectedClass = Workspace.Classes.FirstOrDefault();

        if (_selectedSubject is null || (_selectedClass is not null && !_selectedClass.Subjects.Contains(_selectedSubject)))
            _selectedSubject = _selectedClass?.Subjects.FirstOrDefault();

        OnPropertyChanged(nameof(SelectedClass));
        OnPropertyChanged(nameof(SelectedSubject));
        WorkspaceChanged?.Invoke(this, EventArgs.Empty);
    }

    public void NavigateTo(string pageKey) => NavigateRequested?.Invoke(pageKey);

    public void SetBusy(string message, bool indeterminate = true, double progress = 0)
    {
        StatusText = message;
        IsBusy = true;
        IsProgressIndeterminate = indeterminate;
        ProgressValue = progress;
    }

    public void ClearBusy(string? doneMessage = null)
    {
        IsBusy = false;
        IsProgressIndeterminate = false;
        ProgressValue = 0;
        if (!string.IsNullOrWhiteSpace(doneMessage))
            StatusText = doneMessage;
    }

    private void OnPropertyChanged([CallerMemberName] string? propName = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propName));
}
