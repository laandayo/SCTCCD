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
    public SqlServerStorageService SqlStorageService { get; } = new();
    public SqlRealtimeSyncService RealtimeSyncService { get; } = new();
    public ExcelImportService ImportService { get; } = new();
    public GitHubUpdateService UpdateService { get; } = new();

    /// <summary>
    /// Cho phép đồng bộ cập nhật giao diện về UI Thread của WPF (để null trong unit test).
    /// </summary>
    public Action<Action>? UiDispatcher { get; set; }

    private readonly SemaphoreSlim _sqlSyncLock = new(1, 1);
    private int _sqlSyncPending;
    private string? _lastSqlSyncError;

    public bool IsSqlServerMode
        => string.Equals(SettingsService.Current.StorageMode, "SqlServer", StringComparison.OrdinalIgnoreCase);

    public bool IsRealtimeSyncActive => RealtimeSyncService.IsListening;
    public bool HasSqlSyncError => !string.IsNullOrWhiteSpace(_lastSqlSyncError);

    public string StorageModeSummary
        => IsSqlServerMode
            ? (HasSqlSyncError
                ? "⚠️ SQL: Chưa đồng bộ"
                : (IsRealtimeSyncActive
                    ? $"🗄️ SQL: {SettingsService.Current.SqlDatabaseName} ⚡"
                    : $"🗄️ SQL: {SettingsService.Current.SqlDatabaseName}"))
            : "💾 Local JSON";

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

    private bool _isInspectMode = true;
    /// <summary>
    /// Chế độ Dò (Chỉ xem dữ liệu, khóa toàn bộ thao tác thay đổi). Mặc định bật mỗi khi mở phần mềm.
    /// </summary>
    public bool IsInspectMode
    {
        get => _isInspectMode;
        set
        {
            if (_isInspectMode == value) return;
            _isInspectMode = value;
            OnPropertyChanged();
            OnPropertyChanged(nameof(IsEditMode));
            StatusText = _isInspectMode
                ? "🔒 Đã chuyển sang Chế độ Dò (Chỉ xem) — dữ liệu được khóa bảo vệ."
                : "✏️ Đã mở khóa Chế độ Chỉnh sửa — mọi thay đổi sẽ được lưu bình thường.";
            InspectModeChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    public bool IsEditMode => !_isInspectMode;

    public event PropertyChangedEventHandler? PropertyChanged;
    public event EventHandler? WorkspaceChanged;
    public event EventHandler? InspectModeChanged;
    public event Action<string>? NavigateRequested;
    public event Action<SchoolClass, StudentProfile>? StudentDetailRequested;
    public event Action<SchoolClass, string>? SqlSyncConflictDetected;

    public void OpenStudentDetail(SchoolClass sc, StudentProfile st)
        => StudentDetailRequested?.Invoke(sc, st);

    public bool GuardEditMode(string? actionName = null)
    {
        if (!IsInspectMode) return true;
        var suffix = string.IsNullOrWhiteSpace(actionName) ? string.Empty : $" ({actionName})";
        StatusText = $"🔒 Đang ở Chế độ Dò (Chỉ xem){suffix} — Giữ nút tròn 2 giây ở thanh bên trái để mở khóa chỉnh sửa.";
        return false;
    }

    private HashSet<string> _syncedClassIds = new(StringComparer.OrdinalIgnoreCase);
    private int _syncedTemplateCount;
    private int _syncedCatalogCount;
    private int _syncedExamRoomsCount;
    private int _syncedExamSchedulesCount;
    private int _syncedConductCount;
    private int _syncedDepartmentCount;
    private int _syncedTeachersCount;
    private int _syncedConductYearsCount;

    public AppShellController(AppSettingsService settingsService, WorkspaceStorageService storageService)
    {
        SettingsService = settingsService;
        StorageService = storageService;

        if (!SettingsService.Current.SqlUseWindowsAuth &&
            !string.IsNullOrWhiteSpace(SettingsService.Current.SqlEncryptedPassword))
        {
            var restored = SqlSecretProtector.Unprotect(SettingsService.Current.SqlEncryptedPassword);
            if (!string.IsNullOrEmpty(restored))
                SqlStorageService.RuntimeSqlPassword = restored;
        }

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

        RealtimeSyncService.RemoteChangeDetected += OnRemoteSqlChangeDetected;
        RealtimeSyncService.ListenerStatusChanged += _ => DispatchToUi(() =>
        {
            OnPropertyChanged(nameof(IsRealtimeSyncActive));
            OnPropertyChanged(nameof(StorageModeSummary));
        });
    }

    private void DispatchToUi(Action action)
    {
        if (UiDispatcher is not null)
            UiDispatcher(action);
        else
            action();
    }

    private void OnRemoteSqlChangeDetected(SqlRemoteChangeSignal signal)
    {
        _ = ApplyRemoteSqlUpdateAsync(signal);
    }

    private async Task ApplyRemoteSqlUpdateAsync(SqlRemoteChangeSignal signal)
    {
        if (!IsSqlServerMode) return;
        await _sqlSyncLock.WaitAsync();
        try
        {
            var prevClassId = _selectedClass?.Id;
            var prevSubjectId = _selectedSubject?.Id;

            var sqlWs = await SqlStorageService.LoadWorkspaceAsync(SettingsService.Current);
            var sqlCohortMap = await SqlStorageService.LoadCohortYearMapAsync(SettingsService.Current);

            DispatchToUi(() =>
            {
                if (sqlCohortMap.Count > 0)
                {
                    foreach (var kv in sqlCohortMap)
                        SettingsService.Current.CohortAcademicYearMap[kv.Key] = kv.Value;
                    SettingsService.Save();
                }

                Workspace = sqlWs;
                if (!string.IsNullOrWhiteSpace(prevClassId))
                    _selectedClass = Workspace.Classes.FirstOrDefault(c => string.Equals(c.Id, prevClassId, StringComparison.OrdinalIgnoreCase))
                                     ?? Workspace.Classes.FirstOrDefault();
                else
                    _selectedClass = Workspace.Classes.FirstOrDefault();

                if (_selectedClass is not null && !string.IsNullOrWhiteSpace(prevSubjectId))
                    _selectedSubject = _selectedClass.Subjects.FirstOrDefault(s => string.Equals(s.Id, prevSubjectId, StringComparison.OrdinalIgnoreCase))
                                       ?? _selectedClass.Subjects.FirstOrDefault();
                else
                    _selectedSubject = _selectedClass?.Subjects.FirstOrDefault();

                SnapshotSyncedState();
                SaveLocalCacheOnly();
                NotifyWorkspaceMutated();

                var machine = string.IsNullOrWhiteSpace(signal.MachineName) ? "máy khác" : signal.MachineName;
                StatusText = $"⚡ Đã tự động cập nhật dữ liệu mới từ {machine} ({signal.Summary}) lúc {DateTime.Now:HH:mm:ss}.";
            });
        }
        catch (Exception ex)
        {
            DispatchToUi(() =>
                StatusText = $"⚠️ Có thay đổi mới trên SQL Server nhưng tạm chưa tải được: {ex.Message}");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    public async Task<string> StartOrRestartRealtimeSyncAsync()
    {
        if (!IsSqlServerMode)
        {
            RealtimeSyncService.Stop();
            DispatchToUi(() =>
            {
                OnPropertyChanged(nameof(IsRealtimeSyncActive));
                OnPropertyChanged(nameof(StorageModeSummary));
            });
            return "Đang dùng Local JSON (không cần lắng nghe SQL Service Broker).";
        }

        if (!SettingsService.Current.SqlUseWindowsAuth && string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword))
        {
            RealtimeSyncService.Stop();
            return "Chưa có mật khẩu SQL Login trong phiên chạy để bật đồng bộ tức thì.";
        }

        var connStr = SqlStorageService.BuildConnectionString(SettingsService.Current);
        await RealtimeSyncService.StartAsync(connStr, SqlStorageService.ClientInstanceId);
        DispatchToUi(() =>
        {
            OnPropertyChanged(nameof(IsRealtimeSyncActive));
            OnPropertyChanged(nameof(StorageModeSummary));
        });
        return RealtimeSyncService.LastStatusMessage;
    }

    public void ShutdownRealtimeSync() => RealtimeSyncService.Dispose();

    public void SaveWorkspace(bool allClassesDirty = false)
    {
        if (!GuardEditMode("lưu dữ liệu")) return;
        if (allClassesDirty)
        {
            foreach (var c in Workspace.Classes)
            {
                c.IsDirtyForSql = true;
                c.LastModifiedUtc = DateTime.UtcNow;
            }
        }
        else if (SelectedClass is not null)
        {
            SelectedClass.IsDirtyForSql = true;
            SelectedClass.LastModifiedUtc = DateTime.UtcNow;
        }
        SaveLocalCacheOnly();
        StatusText = $"Đã lưu dữ liệu lúc {DateTime.Now:HH:mm:ss} ({Workspace.Classes.Count} lớp, {Workspace.Classes.Sum(c => c.Students.Count)} HS).";
        TriggerSqlSyncIfEnabled();
        NotifyWorkspaceMutated();
    }

    public void SaveWorkspaceQuiet()
    {
        if (!GuardEditMode("lưu tự động")) return;
        if (SelectedClass is not null)
        {
            SelectedClass.IsDirtyForSql = true;
            SelectedClass.LastModifiedUtc = DateTime.UtcNow;
        }
        SaveLocalCacheOnly();
        TriggerSqlSyncIfEnabled();
    }

    public void SaveSubjectCatalog()
    {
        if (!GuardEditMode("lưu danh mục môn học")) return;
        SaveLocalCacheOnly();
        StatusText = $"Đã lưu Danh mục Môn học ({Workspace.SubjectCatalog.Count} môn).";
        if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
        {
            _ = SyncCatalogBackgroundAsync();
        }
        NotifyWorkspaceMutated();
    }

    private async Task SyncCatalogBackgroundAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            await SqlStorageService.SyncSubjectCatalogAsync(Workspace.SubjectCatalog, SettingsService.Current);
            _syncedCatalogCount = Workspace.SubjectCatalog.Count;
            StatusText = $"Đã đồng bộ Danh mục Môn học ({Workspace.SubjectCatalog.Count} môn) lên SQL Server.";
        }
        catch (Exception ex)
        {
            StatusText = $"Đã lưu Danh mục Môn học cục bộ (chưa đồng bộ SQL: {ex.Message}).";
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    public bool AddExamRoom(string roomName)
    {
        var clean = roomName?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(clean)) return false;
        if (Workspace.ExamRooms.Any(x => x.Equals(clean, StringComparison.OrdinalIgnoreCase)))
            return false;

        Workspace.ExamRooms.Add(clean);
        Workspace.ExamRooms.Sort(StringComparer.OrdinalIgnoreCase);
        SaveLocalCacheOnly();
        StatusText = $"Đã thêm phòng thi '{clean}' vào danh mục.";
        if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
        {
            _ = SyncExamRoomsBackgroundAsync();
        }
        return true;
    }

    public bool DeleteExamRoom(string roomName)
    {
        var clean = roomName?.Trim() ?? string.Empty;
        int removed = Workspace.ExamRooms.RemoveAll(x => x.Equals(clean, StringComparison.OrdinalIgnoreCase));
        if (removed == 0) return false;

        SaveLocalCacheOnly();
        StatusText = $"Đã xóa phòng thi '{clean}' khỏi danh mục.";
        if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
        {
            _ = SyncExamRoomsBackgroundAsync();
        }
        return true;
    }

    private async Task SyncExamRoomsBackgroundAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            await SqlStorageService.SyncExamRoomsAsync(Workspace.ExamRooms, SettingsService.Current);
            _syncedExamRoomsCount = Workspace.ExamRooms.Count;
            DispatchToUi(() =>
                StatusText = $"Đã đồng bộ danh mục Phòng thi ({Workspace.ExamRooms.Count} phòng) lên SQL Server.");
        }
        catch (Exception ex)
        {
            DispatchToUi(() =>
                StatusText = $"Đã lưu Phòng thi cục bộ (chưa đồng bộ SQL: {ex.Message}).");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    public void SaveExamPaperSchedules()
    {
        SaveLocalCacheOnly();
        StatusText = $"Đã lưu lịch In biên bản thi ({Workspace.ExamPaperSchedules.Count} môn).";
        if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
        {
            _ = SyncExamPaperSchedulesBackgroundAsync();
        }
    }

    public void SaveConductRecords()
    {
        if (!GuardEditMode("lưu danh sách rèn luyện")) return;
        SaveLocalCacheOnly();
        StatusText = $"Đã lưu Danh sách Rèn luyện ({Workspace.ConductRecords.Count} bản ghi).";
        if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
        {
            _ = SyncConductBackgroundAsync();
        }
        NotifyWorkspaceMutated();
    }

    public void SaveDepartments()
    {
        if (!GuardEditMode("lưu danh sách ngành")) return;
        SaveLocalCacheOnly();
        StatusText = $"Đã lưu Danh sách Ngành ({Workspace.Departments.Count} ngành).";
        if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
        {
            _ = SyncDepartmentsBackgroundAsync();
        }
        NotifyWorkspaceMutated();
    }

    public void SaveTeachers(bool triggerClassSync = false)
    {
        if (!GuardEditMode("lưu danh sách giáo viên")) return;
        SaveLocalCacheOnly();
        StatusText = $"Đã lưu Danh sách Giáo viên ({Workspace.Teachers.Count} giáo viên).";
        if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
        {
            _ = SyncTeachersBackgroundAsync();
            if (triggerClassSync) TriggerSqlSyncIfEnabled();
        }
        NotifyWorkspaceMutated();
    }

    public bool AddConductAcademicYear(string rawYear)
    {
        if (!GuardEditMode("tạo năm học rèn luyện")) return false;
        var norm = ConductAndDepartmentService.NormalizeAcademicYear(rawYear);
        if (string.IsNullOrWhiteSpace(norm)) return false;
        if (!Workspace.ConductAcademicYears.Any(y => y.Equals(norm, StringComparison.OrdinalIgnoreCase)))
        {
            Workspace.ConductAcademicYears.Add(norm);
            Workspace.ConductAcademicYears.Sort(StringComparer.OrdinalIgnoreCase);
            SaveLocalCacheOnly();
            StatusText = $"Đã thêm năm học rèn luyện '{norm}'.";
            if (IsSqlServerMode && (SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword)))
            {
                _ = SyncConductYearsBackgroundAsync();
            }
            NotifyWorkspaceMutated();
            return true;
        }
        return false;
    }

    private async Task SyncTeachersBackgroundAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            var snapshot = Workspace.Teachers.ToList();
            await SqlStorageService.SyncTeachersAsync(snapshot, SettingsService.Current);
            _syncedTeachersCount = snapshot.Count;
            DispatchToUi(() =>
                StatusText = $"Đã đồng bộ Danh sách Giáo viên ({snapshot.Count} GV) lên SQL Server.");
        }
        catch (Exception ex)
        {
            DispatchToUi(() =>
                StatusText = $"Đã lưu Giáo viên cục bộ (chưa đồng bộ SQL: {ex.Message}).");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    private async Task SyncConductYearsBackgroundAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            var snapshot = Workspace.ConductAcademicYears.ToList();
            await SqlStorageService.SyncConductAcademicYearsAsync(snapshot, SettingsService.Current);
            _syncedConductYearsCount = snapshot.Count;
        }
        catch (Exception ex)
        {
            DispatchToUi(() =>
                StatusText = $"Đã lưu Năm học RL cục bộ (chưa đồng bộ SQL: {ex.Message}).");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    private async Task SyncConductBackgroundAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            var snapshot = Workspace.ConductRecords.ToList();
            await SqlStorageService.SyncConductRecordsAsync(snapshot, SettingsService.Current);
            _syncedConductCount = snapshot.Count;
            DispatchToUi(() =>
                StatusText = $"Đã đồng bộ Danh sách Rèn luyện ({snapshot.Count} bản ghi) lên SQL Server.");
        }
        catch (Exception ex)
        {
            DispatchToUi(() =>
                StatusText = $"Đã lưu Rèn luyện cục bộ (chưa đồng bộ SQL: {ex.Message}).");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    private async Task SyncDepartmentsBackgroundAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            var snapshot = Workspace.Departments.ToList();
            await SqlStorageService.SyncDepartmentsAsync(snapshot, SettingsService.Current);
            _syncedDepartmentCount = snapshot.Count;
            DispatchToUi(() =>
                StatusText = $"Đã đồng bộ Danh sách Ngành ({snapshot.Count} ngành) lên SQL Server.");
        }
        catch (Exception ex)
        {
            DispatchToUi(() =>
                StatusText = $"Đã lưu Danh sách Ngành cục bộ (chưa đồng bộ SQL: {ex.Message}).");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    private async Task SyncExamPaperSchedulesBackgroundAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            var snapshot = Workspace.ExamPaperSchedules.ToList();
            await SqlStorageService.SyncExamPaperSchedulesAsync(snapshot, SettingsService.Current);
            _syncedExamSchedulesCount = snapshot.Count;
            DispatchToUi(() =>
                StatusText = $"Đã lưu & đồng bộ lịch In biên bản thi ({snapshot.Count} môn) lên SQL Server.");
        }
        catch (Exception ex)
        {
            DispatchToUi(() =>
                StatusText = $"Đã lưu lịch In biên bản thi cục bộ (chưa đồng bộ SQL: {ex.Message}).");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    private void SaveLocalCacheOnly()
    {
        var customPath = SettingsService.Current.LastWorkspacePath;
        StorageService.Save(Workspace, !string.IsNullOrWhiteSpace(customPath) ? customPath : null);
    }

    private void SetSqlSyncError(string? error)
    {
        _lastSqlSyncError = error;
        DispatchToUi(() =>
        {
            OnPropertyChanged(nameof(HasSqlSyncError));
            OnPropertyChanged(nameof(StorageModeSummary));
        });
    }

    private void TriggerSqlSyncIfEnabled()
    {
        if (!IsSqlServerMode)
        {
            SetSqlSyncError(null);
            return;
        }
        if (!SettingsService.Current.SqlUseWindowsAuth && string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword))
        {
            const string warn = "Thiếu mật khẩu SQL Login — chưa đồng bộ lên SQL Server.";
            SetSqlSyncError(warn);
            StatusText = $"⚠️ {warn} Hãy vào Cài đặt nhập mật khẩu và lưu lại.";
            return;
        }
        Interlocked.Exchange(ref _sqlSyncPending, 1);
        _ = SyncWorkspaceToSqlBackgroundAsync();
    }

    private async Task SyncWorkspaceToSqlBackgroundAsync()
    {
        if (!await _sqlSyncLock.WaitAsync(0)) return;
        try
        {
            while (Interlocked.Exchange(ref _sqlSyncPending, 0) == 1)
            {
                var currentIds = Workspace.Classes.Select(c => c.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);
                bool anyClassDeleted = _syncedClassIds.Count > 0 && _syncedClassIds.Any(id => !currentIds.Contains(id));

                if (anyClassDeleted)
                {
                    await SqlStorageService.SaveWorkspaceAsync(Workspace, SettingsService.Current);
                    SnapshotSyncedState();
                    SetSqlSyncError(null);
                    DispatchToUi(() =>
                        StatusText = $"Đã đồng bộ toàn bộ SQL Server ({SettingsService.Current.SqlDatabaseName}) lúc {DateTime.Now:HH:mm:ss}.");
                    continue;
                }

                bool syncedAnything = false;
                string? conflictMessage = null;
                for (int i = 0; i < Workspace.Classes.Count; i++)
                {
                    var sc = Workspace.Classes[i];
                    if (!sc.IsDirtyForSql && sc.SqlRowVersion != 0)
                        continue;

                    var res = await SqlStorageService.SaveClassIncrementalAsync(sc, i, SettingsService.Current, forceOverwrite: false);
                    if (res.HasConflict)
                    {
                        conflictMessage = res.Message;
                        SqlSyncConflictDetected?.Invoke(sc, res.Message);
                        continue; // Không dừng lại — tiếp tục đồng bộ các lớp mới/không xung đột (VD: Khóa 29)
                    }

                    syncedAnything = true;
                    DispatchToUi(() =>
                        StatusText = $"Đã đồng bộ lớp '{sc.Name}' (RowVersion={res.NewRowVersion}) lên SQL lúc {DateTime.Now:HH:mm:ss}.");
                }

                if (Workspace.CustomTemplates.Count != _syncedTemplateCount)
                {
                    await SqlStorageService.SyncCustomTemplatesAsync(Workspace.CustomTemplates, SettingsService.Current);
                    _syncedTemplateCount = Workspace.CustomTemplates.Count;
                    syncedAnything = true;
                }

                if (Workspace.SubjectCatalog.Count != _syncedCatalogCount)
                {
                    await SqlStorageService.SyncSubjectCatalogAsync(Workspace.SubjectCatalog, SettingsService.Current);
                    _syncedCatalogCount = Workspace.SubjectCatalog.Count;
                    syncedAnything = true;
                }

                if (Workspace.ExamRooms.Count != _syncedExamRoomsCount)
                {
                    await SqlStorageService.SyncExamRoomsAsync(Workspace.ExamRooms, SettingsService.Current);
                    _syncedExamRoomsCount = Workspace.ExamRooms.Count;
                    syncedAnything = true;
                }

                if (Workspace.ExamPaperSchedules.Count != _syncedExamSchedulesCount)
                {
                    await SqlStorageService.SyncExamPaperSchedulesAsync(Workspace.ExamPaperSchedules.ToList(), SettingsService.Current);
                    _syncedExamSchedulesCount = Workspace.ExamPaperSchedules.Count;
                    syncedAnything = true;
                }

                if (Workspace.ConductRecords.Count != _syncedConductCount)
                {
                    await SqlStorageService.SyncConductRecordsAsync(Workspace.ConductRecords.ToList(), SettingsService.Current);
                    _syncedConductCount = Workspace.ConductRecords.Count;
                    syncedAnything = true;
                }

                if (Workspace.Departments.Count != _syncedDepartmentCount)
                {
                    await SqlStorageService.SyncDepartmentsAsync(Workspace.Departments.ToList(), SettingsService.Current);
                    _syncedDepartmentCount = Workspace.Departments.Count;
                    syncedAnything = true;
                }

                if (Workspace.Teachers.Count != _syncedTeachersCount)
                {
                    await SqlStorageService.SyncTeachersAsync(Workspace.Teachers.ToList(), SettingsService.Current);
                    _syncedTeachersCount = Workspace.Teachers.Count;
                    syncedAnything = true;
                }

                if (Workspace.ConductAcademicYears.Count != _syncedConductYearsCount)
                {
                    await SqlStorageService.SyncConductAcademicYearsAsync(Workspace.ConductAcademicYears.ToList(), SettingsService.Current);
                    _syncedConductYearsCount = Workspace.ConductAcademicYears.Count;
                    syncedAnything = true;
                }

                if (syncedAnything)
                {
                    SnapshotSyncedState();
                    SaveLocalCacheOnly();
                }

                if (conflictMessage is not null)
                    SetSqlSyncError(conflictMessage);
                else
                    SetSqlSyncError(null);
            }
        }
        catch (Exception ex)
        {
            SetSqlSyncError($"Chưa đồng bộ được SQL Server: {ex.Message}");
            DispatchToUi(() =>
                StatusText = $"⚠️ Đã lưu Local JSON (chưa đồng bộ được SQL Server: {ex.Message}).");
        }
        finally
        {
            _sqlSyncLock.Release();
            if (Volatile.Read(ref _sqlSyncPending) == 1)
                _ = SyncWorkspaceToSqlBackgroundAsync();
        }
    }

    public async Task<(bool Ok, string Message)> ForceSyncSelectedClassToSqlAsync(SchoolClass sc)
    {
        if (!GuardEditMode("ghi đè SQL Server"))
            return (false, StatusText);
        await _sqlSyncLock.WaitAsync();
        try
        {
            int idx = Math.Max(0, Workspace.Classes.IndexOf(sc));
            SetBusy($"Đang ghi đè lớp '{sc.Name}' lên SQL Server...", indeterminate: true);
            var res = await SqlStorageService.SaveClassIncrementalAsync(sc, idx, SettingsService.Current, forceOverwrite: true);
            SnapshotSyncedState();
            SaveLocalCacheOnly();
            SetSqlSyncError(null);
            ClearBusy(res.Message);
            return (res.Success, res.Message);
        }
        catch (Exception ex)
        {
            SetSqlSyncError($"Lỗi ghi đè SQL Server: {ex.Message}");
            ClearBusy("Lỗi ghi đè SQL Server.");
            return (false, $"Lỗi ghi đè lớp '{sc.Name}' lên SQL Server: {ex.Message}");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    public async Task<(bool Ok, string Message)> PushWorkspaceToSqlAsync()
    {
        if (!GuardEditMode("đẩy dữ liệu lên SQL Server"))
            return (false, StatusText);
        await _sqlSyncLock.WaitAsync();
        try
        {
            SetBusy($"Đang đẩy dữ liệu lên SQL Server ({SettingsService.Current.SqlDatabaseName})...", indeterminate: true);
            await SqlStorageService.SaveWorkspaceAsync(Workspace, SettingsService.Current);
            SnapshotSyncedState();
            SaveLocalCacheOnly();
            SetSqlSyncError(null);
            var msg = $"Đã đẩy thành công {Workspace.Classes.Count} lớp ({Workspace.Classes.Sum(c => c.Students.Count)} HV) lên SQL Server [{SettingsService.Current.SqlDatabaseName}].";
            ClearBusy(msg);
            OnPropertyChanged(nameof(StorageModeSummary));
            _ = StartOrRestartRealtimeSyncAsync();
            return (true, msg);
        }
        catch (Exception ex)
        {
            SetSqlSyncError($"Lỗi đẩy SQL Server: {ex.Message}");
            ClearBusy("Lỗi đồng bộ SQL Server.");
            return (false, $"Lỗi đẩy dữ liệu lên SQL Server: {ex.Message}");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    public async Task<(bool Ok, string Message)> PullWorkspaceFromSqlAsync()
    {
        await _sqlSyncLock.WaitAsync();
        try
        {
            SetBusy($"Đang tải dữ liệu từ SQL Server ({SettingsService.Current.SqlDatabaseName})...", indeterminate: true);
            var sqlWs = await SqlStorageService.LoadWorkspaceAsync(SettingsService.Current);
            if (sqlWs.Classes.Count == 0 && sqlWs.CustomTemplates.Count == 0)
            {
                ClearBusy("CSDL SQL Server hiện đang trống (0 lớp).");
                return (false, "CSDL SQL Server hiện chưa có dữ liệu lớp học nào. Bạn có thể nhấn 'Đẩy Dữ Liệu Lên SQL' để nạp dữ liệu hiện tại vào CSDL.");
            }

            Workspace = sqlWs;
            SnapshotSyncedState();
            SaveLocalCacheOnly();
            NotifyWorkspaceMutated();
            var msg = $"Đã tải {Workspace.Classes.Count} lớp ({Workspace.Classes.Sum(c => c.Students.Count)} HV) từ SQL Server [{SettingsService.Current.SqlDatabaseName}].";
            ClearBusy(msg);
            OnPropertyChanged(nameof(StorageModeSummary));
            _ = StartOrRestartRealtimeSyncAsync();
            return (true, msg);
        }
        catch (Exception ex)
        {
            ClearBusy("Lỗi tải dữ liệu từ SQL Server.");
            return (false, $"Lỗi tải từ SQL Server: {ex.Message}");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    private void SnapshotSyncedState()
    {
        _syncedClassIds = Workspace.Classes.Select(c => c.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);
        _syncedTemplateCount = Workspace.CustomTemplates.Count;
        _syncedCatalogCount = Workspace.SubjectCatalog.Count;
        _syncedExamRoomsCount = Workspace.ExamRooms.Count;
        _syncedExamSchedulesCount = Workspace.ExamPaperSchedules.Count;
        _syncedConductCount = Workspace.ConductRecords.Count;
        _syncedDepartmentCount = Workspace.Departments.Count;
        _syncedTeachersCount = Workspace.Teachers.Count;
        _syncedConductYearsCount = Workspace.ConductAcademicYears.Count;
    }

    public async Task<(int UpdatedLocal, int UpdatedSql, string Message)> BulkUpdateCohortYearsAsync(
        Dictionary<string, string> cohortMap,
        bool detectFromNameFirst)
    {
        if (!GuardEditMode("cập nhật hàng loạt niên khóa"))
            return (0, 0, StatusText);
        SettingsService.Current.CohortAcademicYearMap = cohortMap;
        SettingsService.Save();

        int localUpdated = CohortCatalogHelper.BulkApplyCohortAndYears(Workspace.Classes, cohortMap, detectFromNameFirst);
        SaveLocalCacheOnly();
        NotifyWorkspaceMutated();

        if (!IsSqlServerMode)
        {
            var localMsg = $"Đã cập nhật hàng loạt Khóa / Niên khóa cho {localUpdated}/{Workspace.Classes.Count} lớp (Local JSON).";
            StatusText = localMsg;
            return (localUpdated, 0, localMsg);
        }

        if (!SettingsService.Current.SqlUseWindowsAuth && string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword))
        {
            var warnMsg = $"Đã cập nhật {localUpdated} lớp trên máy (chưa đồng bộ SQL Server vì thiếu mật khẩu SQL Login).";
            StatusText = warnMsg;
            return (localUpdated, 0, warnMsg);
        }

        await _sqlSyncLock.WaitAsync();
        try
        {
            SetBusy("Đang cập nhật hàng loạt Khóa & Niên khóa lên SQL Server...", indeterminate: true);
            int sqlRows = await SqlStorageService.BulkUpdateClassCohortsInSqlAsync(Workspace.Classes, cohortMap, SettingsService.Current);
            SaveLocalCacheOnly();
            var okMsg = $"Đã cập nhật hàng loạt {localUpdated}/{Workspace.Classes.Count} lớp trên app và đồng bộ {sqlRows} lớp vào SQL Server [{SettingsService.Current.SqlDatabaseName}].";
            ClearBusy(okMsg);
            return (localUpdated, sqlRows, okMsg);
        }
        catch (Exception ex)
        {
            ClearBusy("Lỗi cập nhật Niên khóa lên SQL Server.");
            return (localUpdated, 0, $"Đã cập nhật cục bộ {localUpdated} lớp, nhưng lỗi khi lưu SQL Server: {ex.Message}");
        }
        finally
        {
            _sqlSyncLock.Release();
        }
    }

    public async Task TryLoadFromSqlOnStartupAsync()
    {
        OnPropertyChanged(nameof(StorageModeSummary));
        if (!IsSqlServerMode) return;
        if (!SettingsService.Current.SqlUseWindowsAuth && string.IsNullOrEmpty(SqlStorageService.RuntimeSqlPassword))
        {
            StatusText = "Đang dùng bản cache Local JSON (vào Cài đặt nhập mật khẩu SQL Login để kết nối SQL Server).";
            return;
        }

        await _sqlSyncLock.WaitAsync();
        try
        {
            var sqlWs = await SqlStorageService.LoadWorkspaceAsync(SettingsService.Current);
            var sqlCohortMap = await SqlStorageService.LoadCohortYearMapAsync(SettingsService.Current);
            if (sqlCohortMap.Count > 0)
            {
                foreach (var kv in sqlCohortMap)
                    SettingsService.Current.CohortAcademicYearMap[kv.Key] = kv.Value;
                SettingsService.Save();
            }

            if (sqlWs.Classes.Count > 0 || sqlWs.CustomTemplates.Count > 0 || sqlWs.SubjectCatalog.Count > 0)
            {
                Workspace = sqlWs;
                SnapshotSyncedState();
                SaveLocalCacheOnly();
                NotifyWorkspaceMutated();
                StatusText = $"Đã tải dữ liệu từ SQL Server [{SettingsService.Current.SqlDatabaseName}] ({Workspace.Classes.Count} lớp).";
            }

            _ = StartOrRestartRealtimeSyncAsync();
        }
        catch (Exception ex)
        {
            StatusText = $"Không kết nối được SQL Server lúc khởi động, tạm dùng cache Local JSON ({ex.Message}).";
        }
        finally
        {
            _sqlSyncLock.Release();
        }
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
        {
            StatusText = !string.IsNullOrWhiteSpace(_lastSqlSyncError)
                ? $"{doneMessage} | ⚠️ {_lastSqlSyncError}"
                : doneMessage;
        }
    }

    public void RefreshStorageModeSummary() => OnPropertyChanged(nameof(StorageModeSummary));

    private void OnPropertyChanged([CallerMemberName] string? propName = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propName));
}
