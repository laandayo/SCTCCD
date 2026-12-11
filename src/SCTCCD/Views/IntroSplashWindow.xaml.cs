using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace SCTCCD.Views;

public partial class IntroSplashWindow : Window
{
    private sealed record GifFrameInfo(
        byte[] PixelsPbgra32,
        int Left,
        int Top,
        int Width,
        int Height,
        int CumulativeEndMs,
        byte Disposal);

    private readonly List<GifFrameInfo> _frames = [];
    private byte[] _canvas = [];
    private WriteableBitmap? _writeableBitmap;
    private int _canvasWidth;
    private int _canvasHeight;
    private int _totalLoopDurationMs;
    private int _renderedFrameIndex = -1;
    private readonly Stopwatch _stopwatch = new();
    private DispatcherTimer? _timer;
    private bool _isFinishing;

    public event EventHandler? IntroCompleted;

    public IntroSplashWindow()
    {
        InitializeComponent();
        Loaded += OnLoaded;
    }

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        try
        {
            if (!LoadGifFrames() || _frames.Count == 0)
            {
                CompleteImmediately();
                return;
            }

            _writeableBitmap = new WriteableBitmap(_canvasWidth, _canvasHeight, 96, 96, PixelFormats.Pbgra32, null);
            GifSurface.Width = _canvasWidth;
            GifSurface.Height = _canvasHeight;
            GifSurface.Source = _writeableBitmap;

            RenderUpToFrame(0);
            _stopwatch.Start();

            _timer = new DispatcherTimer(DispatcherPriority.Render)
            {
                Interval = TimeSpan.FromMilliseconds(15)
            };
            _timer.Tick += OnTick;
            _timer.Start();
        }
        catch
        {
            CompleteImmediately();
        }
    }

    private bool LoadGifFrames()
    {
        Stream? stream = null;
        var externalGif = Path.Combine(AppContext.BaseDirectory, "natie.gif");
        if (File.Exists(externalGif))
        {
            stream = File.OpenRead(externalGif);
        }
        else
        {
            var resourceInfo = Application.GetResourceStream(new Uri("pack://application:,,,/Assets/natie.gif", UriKind.Absolute));
            stream = resourceInfo?.Stream;
        }

        if (stream is null) return false;

        using (stream)
        {
            var decoder = new GifBitmapDecoder(stream, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
            if (decoder.Frames.Count == 0) return false;

            _canvasWidth = decoder.Frames[0].PixelWidth;
            _canvasHeight = decoder.Frames[0].PixelHeight;

            if (decoder.Metadata is BitmapMetadata rootMeta)
            {
                _canvasWidth = ReadUShortMeta(rootMeta, "/logscrdesc/Width", _canvasWidth);
                _canvasHeight = ReadUShortMeta(rootMeta, "/logscrdesc/Height", _canvasHeight);
            }

            _canvas = new byte[_canvasWidth * _canvasHeight * 4];
            int cumulativeMs = 0;

            foreach (var frame in decoder.Frames)
            {
                int left = 0;
                int top = 0;
                int delayMs = 70;
                byte disposal = 0;

                if (frame.Metadata is BitmapMetadata meta)
                {
                    left = ReadUShortMeta(meta, "/imgdesc/Left", 0);
                    top = ReadUShortMeta(meta, "/imgdesc/Top", 0);
                    int rawDelay = ReadUShortMeta(meta, "/grctlext/Delay", 7);
                    delayMs = Math.Max(20, rawDelay * 10);
                    disposal = ReadByteMeta(meta, "/grctlext/Disposal", 0);
                }

                BitmapSource converted = frame.Format == PixelFormats.Pbgra32
                    ? frame
                    : new FormatConvertedBitmap(frame, PixelFormats.Pbgra32, null, 0);

                int fw = converted.PixelWidth;
                int fh = converted.PixelHeight;
                var buf = new byte[fw * fh * 4];
                converted.CopyPixels(buf, fw * 4, 0);

                cumulativeMs += delayMs;
                _frames.Add(new GifFrameInfo(buf, left, top, fw, fh, cumulativeMs, disposal));
            }

            _totalLoopDurationMs = Math.Max(250, cumulativeMs);
            return true;
        }
    }

    private void OnTick(object? sender, EventArgs e)
    {
        if (_isFinishing) return;

        var elapsed = _stopwatch.ElapsedMilliseconds;
        if (elapsed >= _totalLoopDurationMs)
        {
            RenderUpToFrame(_frames.Count - 1);
            BeginFadeOut();
            return;
        }

        int targetIdx = _frames.Count - 1;
        for (int i = 0; i < _frames.Count; i++)
        {
            if (elapsed < _frames[i].CumulativeEndMs)
            {
                targetIdx = i;
                break;
            }
        }

        if (targetIdx > _renderedFrameIndex)
        {
            RenderUpToFrame(targetIdx);
        }
    }

    private void RenderUpToFrame(int targetIndex)
    {
        if (_writeableBitmap is null) return;

        for (int i = _renderedFrameIndex + 1; i <= targetIndex; i++)
        {
            var f = _frames[i];
            byte[]? previousSnapshot = f.Disposal == 3 ? (byte[])_canvas.Clone() : null;

            CompositeSubFrame(f);

            if (i == targetIndex)
            {
                _writeableBitmap.WritePixels(
                    new Int32Rect(0, 0, _canvasWidth, _canvasHeight),
                    _canvas,
                    _canvasWidth * 4,
                    0);
            }

            // Nếu frame này chưa phải frame cuối cùng đang hiển thị thì áp dụng disposal cho frame tiếp theo
            if (i < targetIndex)
            {
                ApplyDisposal(f, previousSnapshot);
            }
            else
            {
                // Lưu trạng thái disposal ngay sau khi đẩy lên WriteableBitmap để lần vẽ kế tiếp chuẩn xác
                ApplyDisposal(f, previousSnapshot);
            }
        }

        _renderedFrameIndex = targetIndex;
    }

    private void CompositeSubFrame(GifFrameInfo f)
    {
        for (int y = 0; y < f.Height; y++)
        {
            int cy = f.Top + y;
            if (cy < 0 || cy >= _canvasHeight) continue;

            for (int x = 0; x < f.Width; x++)
            {
                int cx = f.Left + x;
                if (cx < 0 || cx >= _canvasWidth) continue;

                int srcIdx = (y * f.Width + x) * 4;
                byte sa = f.PixelsPbgra32[srcIdx + 3];
                if (sa == 0) continue;

                int dstIdx = (cy * _canvasWidth + cx) * 4;
                if (sa == 255)
                {
                    _canvas[dstIdx] = f.PixelsPbgra32[srcIdx];
                    _canvas[dstIdx + 1] = f.PixelsPbgra32[srcIdx + 1];
                    _canvas[dstIdx + 2] = f.PixelsPbgra32[srcIdx + 2];
                    _canvas[dstIdx + 3] = 255;
                }
                else
                {
                    int invA = 255 - sa;
                    _canvas[dstIdx] = (byte)Math.Min(255, f.PixelsPbgra32[srcIdx] + (_canvas[dstIdx] * invA) / 255);
                    _canvas[dstIdx + 1] = (byte)Math.Min(255, f.PixelsPbgra32[srcIdx + 1] + (_canvas[dstIdx + 1] * invA) / 255);
                    _canvas[dstIdx + 2] = (byte)Math.Min(255, f.PixelsPbgra32[srcIdx + 2] + (_canvas[dstIdx + 2] * invA) / 255);
                    _canvas[dstIdx + 3] = (byte)Math.Min(255, sa + (_canvas[dstIdx + 3] * invA) / 255);
                }
            }
        }
    }

    private void ApplyDisposal(GifFrameInfo f, byte[]? previousSnapshot)
    {
        if (f.Disposal == 2)
        {
            for (int y = 0; y < f.Height; y++)
            {
                int cy = f.Top + y;
                if (cy < 0 || cy >= _canvasHeight) continue;
                for (int x = 0; x < f.Width; x++)
                {
                    int cx = f.Left + x;
                    if (cx < 0 || cx >= _canvasWidth) continue;
                    int dstIdx = (cy * _canvasWidth + cx) * 4;
                    _canvas[dstIdx] = 0;
                    _canvas[dstIdx + 1] = 0;
                    _canvas[dstIdx + 2] = 0;
                    _canvas[dstIdx + 3] = 0;
                }
            }
        }
        else if (f.Disposal == 3 && previousSnapshot is not null)
        {
            Buffer.BlockCopy(previousSnapshot, 0, _canvas, 0, _canvas.Length);
        }
    }

    private void BeginFadeOut()
    {
        if (_isFinishing) return;
        _isFinishing = true;
        _timer?.Stop();
        _stopwatch.Stop();

        var fade = new DoubleAnimation(1.0, 0.0, TimeSpan.FromMilliseconds(150));
        fade.Completed += (_, _) => IntroCompleted?.Invoke(this, EventArgs.Empty);
        BeginAnimation(OpacityProperty, fade);
    }

    private void CompleteImmediately()
    {
        if (_isFinishing) return;
        _isFinishing = true;
        _timer?.Stop();
        _stopwatch.Stop();
        IntroCompleted?.Invoke(this, EventArgs.Empty);
    }

    private void OnWindowKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            BeginFadeOut();
        }
    }

    private static int ReadUShortMeta(BitmapMetadata meta, string query, int fallback)
    {
        try
        {
            if (meta.ContainsQuery(query) && meta.GetQuery(query) is ushort us)
                return us;
        }
        catch { }
        return fallback;
    }

    private static byte ReadByteMeta(BitmapMetadata meta, string query, byte fallback)
    {
        try
        {
            if (meta.ContainsQuery(query) && meta.GetQuery(query) is byte b)
                return b;
        }
        catch { }
        return fallback;
    }
}
