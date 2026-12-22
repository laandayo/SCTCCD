using Microsoft.Data.SqlClient;

namespace SCTCCD.Services;

public sealed record SqlRemoteChangeSignal(
    long ChangeVersion,
    string ChangedByClientId,
    string MachineName,
    string Summary,
    DateTime ChangedAtUtc);

/// <summary>
/// Dịch vụ lắng nghe thay đổi CSDL SQL Server theo cơ chế Push (Service Broker / SqlDependency) — hoàn toàn không polling định kỳ.
/// </summary>
public sealed class SqlRealtimeSyncService : IDisposable
{
    private const string WatchSignalSql = """
        SELECT ChangeVersion, LastChangedBy, LastChangedMachine, LastChangedSummary, LastChangedUtc
        FROM dbo.WorkspaceChangeSignal
        WHERE Id = 1
        """;

    private static readonly int[] RetryDelaysSeconds = [2, 5, 10, 30];

    private readonly object _stateLock = new();
    private CancellationTokenSource? _cts;
    private string? _activeConnStr;
    private string _localClientId = string.Empty;
    private long _lastKnownVersion;
    private SqlDependency? _currentDependency;
    private int _retryAttempt;

    public bool IsListening { get; private set; }
    public string LastStatusMessage { get; private set; } = "Chưa bật lắng nghe đồng bộ tức thì.";

    public event Action<SqlRemoteChangeSignal>? RemoteChangeDetected;
    public event Action<string>? ListenerStatusChanged;

    public static bool ShouldProcessRemoteSignal(
        long previousVersion,
        long incomingVersion,
        string? incomingClientId,
        string? localClientId)
    {
        if (incomingVersion <= previousVersion)
            return false;

        if (!string.IsNullOrWhiteSpace(localClientId) &&
            string.Equals(incomingClientId, localClientId, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        return true;
    }

    public async Task StartAsync(string connectionString, string clientInstanceId, CancellationToken ct = default)
    {
        Stop();

        CancellationToken linkedToken;
        lock (_stateLock)
        {
            _activeConnStr = connectionString;
            _localClientId = clientInstanceId;
            _retryAttempt = 0;
            _cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            linkedToken = _cts.Token;
        }

        try
        {
            SqlDependency.Start(connectionString);
            await RegisterAndReadSignalAsync(isInitialRegistration: true, linkedToken);
            SetStatus(true, "Đã bật đồng bộ đẩy tức thì (SQL Service Broker) — tự động cập nhật khi máy khác lưu thay đổi.");
        }
        catch (Exception ex)
        {
            SetStatus(false, $"Chưa bật được đồng bộ đẩy tức thì (Service Broker): {ex.Message}");
            Stop();
        }
    }

    public void Stop()
    {
        string? connToStop;
        SqlDependency? depToDetach;
        CancellationTokenSource? ctsToCancel;

        lock (_stateLock)
        {
            connToStop = _activeConnStr;
            _activeConnStr = null;

            depToDetach = _currentDependency;
            _currentDependency = null;

            ctsToCancel = _cts;
            _cts = null;
        }

        if (depToDetach is not null)
        {
            depToDetach.OnChange -= OnDependencyChanged;
        }

        try
        {
            ctsToCancel?.Cancel();
            ctsToCancel?.Dispose();
        }
        catch
        {
            // Bỏ qua lỗi hủy CTS
        }

        if (!string.IsNullOrWhiteSpace(connToStop))
        {
            try
            {
                SqlDependency.Stop(connToStop);
            }
            catch
            {
                // Bỏ qua lỗi dừng Service Broker nếu mất mạng
            }
        }

        SetStatus(false, "Đã dừng lắng nghe đồng bộ tức thì.");
    }

    private async Task RegisterAndReadSignalAsync(bool isInitialRegistration, CancellationToken ct)
    {
        string? connStr;
        lock (_stateLock)
        {
            connStr = _activeConnStr;
        }
        if (string.IsNullOrWhiteSpace(connStr) || ct.IsCancellationRequested)
            return;

        SqlRemoteChangeSignal? signal = null;

        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await using var cmd = new SqlCommand(WatchSignalSql, conn)
        {
            Notification = null,
            CommandTimeout = 15
        };

        var dep = new SqlDependency(cmd);
        dep.OnChange += OnDependencyChanged;

        lock (_stateLock)
        {
            if (_currentDependency is not null)
                _currentDependency.OnChange -= OnDependencyChanged;
            _currentDependency = dep;
        }

        await using var reader = await cmd.ExecuteReaderAsync(ct);
        if (await reader.ReadAsync(ct))
        {
            signal = new SqlRemoteChangeSignal(
                ChangeVersion: reader.IsDBNull(0) ? 0 : reader.GetInt64(0),
                ChangedByClientId: reader.IsDBNull(1) ? string.Empty : reader.GetString(1),
                MachineName: reader.IsDBNull(2) ? string.Empty : reader.GetString(2),
                Summary: reader.IsDBNull(3) ? string.Empty : reader.GetString(3),
                ChangedAtUtc: reader.IsDBNull(4) ? DateTime.UtcNow : reader.GetDateTime(4));
        }

        if (signal is null)
            return;

        long prevVersion;
        string localId;
        lock (_stateLock)
        {
            prevVersion = _lastKnownVersion;
            localId = _localClientId;
            if (isInitialRegistration || signal.ChangeVersion > _lastKnownVersion)
                _lastKnownVersion = signal.ChangeVersion;
            _retryAttempt = 0;
        }

        if (!isInitialRegistration &&
            ShouldProcessRemoteSignal(prevVersion, signal.ChangeVersion, signal.ChangedByClientId, localId))
        {
            RemoteChangeDetected?.Invoke(signal);
        }
    }

    private void OnDependencyChanged(object sender, SqlNotificationEventArgs e)
    {
        if (sender is SqlDependency dep)
            dep.OnChange -= OnDependencyChanged;

        CancellationToken ct;
        lock (_stateLock)
        {
            if (_cts is null || _cts.IsCancellationRequested || string.IsNullOrWhiteSpace(_activeConnStr))
                return;
            ct = _cts.Token;
        }

        if (e.Info == SqlNotificationInfo.Invalid)
        {
            SetStatus(false, "SQL Server từ chối đăng ký đồng bộ tức thì (SqlNotificationInfo.Invalid). Hãy chạy lại script SCTCCD_Init_SSMS2022.sql trong SSMS 2022.");
            Stop();
            return;
        }

        _ = Task.Run(async () =>
        {
            while (!ct.IsCancellationRequested)
            {
                try
                {
                    await RegisterAndReadSignalAsync(isInitialRegistration: false, ct);
                    SetStatus(true, "Đã bật đồng bộ đẩy tức thì (SQL Service Broker) — tự động cập nhật khi máy khác lưu thay đổi.");
                    return;
                }
                catch (OperationCanceledException)
                {
                    return;
                }
                catch (Exception ex)
                {
                    int delaySec;
                    lock (_stateLock)
                    {
                        var idx = Math.Min(_retryAttempt, RetryDelaysSeconds.Length - 1);
                        delaySec = RetryDelaysSeconds[idx];
                        _retryAttempt++;
                    }

                    SetStatus(false, $"Mất kết nối đồng bộ tức thì ({ex.Message}). Thử lại sau {delaySec}s...");
                    try
                    {
                        await Task.Delay(TimeSpan.FromSeconds(delaySec), ct);
                    }
                    catch (OperationCanceledException)
                    {
                        return;
                    }
                }
            }
        }, ct);
    }

    private void SetStatus(bool listening, string message)
    {
        IsListening = listening;
        LastStatusMessage = message;
        ListenerStatusChanged?.Invoke(message);
    }

    public void Dispose() => Stop();
}
