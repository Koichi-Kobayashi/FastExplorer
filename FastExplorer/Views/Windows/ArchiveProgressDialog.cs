using System.Diagnostics;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FluentWindow = Wpf.Ui.Controls.FluentWindow;
using TitleBar = Wpf.Ui.Controls.TitleBar;

namespace FastExplorer.Views.Windows;

internal sealed class ArchiveProgressDialog : FluentWindow
{
    private readonly TextBlock _status = new() { TextWrapping = TextWrapping.Wrap };
    private readonly TextBlock _current = new() { TextTrimming = TextTrimming.CharacterEllipsis };
    private readonly TextBlock _files = new();
    private readonly TextBlock _bytes = new();
    private readonly TextBlock _speed = new();
    private readonly TextBlock _time = new();
    private readonly ProgressBar _bar = new() { Height = 6, IsIndeterminate = true, Margin = new(0, 8, 0, 12) };
    private readonly Button _cancel = new() { MinWidth = 90, Padding = new(12, 5, 12, 5), HorizontalAlignment = HorizontalAlignment.Right };
    private const double ChartWidth = 450;
    private const double ChartHeight = 60;
    private const double LastPointX = ChartWidth - 2;
    private readonly RateGraph _graph = new() { Width = ChartWidth, Height = ChartHeight };
    private readonly double[] _history = new double[60];
    private readonly string _formatName;
    private readonly Stopwatch _clock = new();
    private TimeSpan _sampleTime;
    private long _sampleBytes;
    private double _rate;
    private int _samples;
    private int _nextSample;

    internal ArchiveProgressDialog(Window owner, ArchiveCreation.Options options)
    {
        Owner = owner;
        _formatName = options.Format == ArchiveCreation.Format.Zip ? "ZIP" : "7z";
        Title = L("ArchiveProgressTitle", "{0} を作成中", _formatName);
        Width = 500;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ShowInTaskbar = false;
        ExtendsContentIntoTitleBar = true;

        var titleBar = new TitleBar { Title = Title, ShowMinimize = false, ShowMaximize = false, ForceShutdown = false };
        titleBar.SetResourceReference(StyleProperty, "DialogTitleBarStyle");
        DockPanel.SetDock(titleBar, Dock.Top);
        var archiveName = new TextBlock
        {
            Text = options.Name + ArchiveCreation.Extension(options.Format),
            TextWrapping = TextWrapping.Wrap,
            FontSize = 20,
            FontWeight = FontWeights.SemiBold,
            Margin = new(0, 0, 0, 8)
        };
        var encryption = new TextBlock
        {
            Text = options.Password == null
                ? L("ArchiveProgressUnencrypted", "暗号化なし")
                : L("ArchiveProgressEncrypted", "暗号化 AES-256"),
            Margin = new(0, 10, 0, 0)
        };
        _graph.SetResourceReference(RateGraph.StrokeProperty, "ProgressBarForeground");
        _graph.SetResourceReference(RateGraph.ThemeBrushProperty, "ApplicationBackgroundBrush");
        _graph.SetResourceReference(RateGraph.SurfaceBrushProperty, "ControlFillColorDefaultBrush");
        var chart = new Canvas { Width = ChartWidth, Height = ChartHeight, ClipToBounds = true, Children = { _graph } };
        chart.SetResourceReference(Panel.BackgroundProperty, "ControlFillColorDefaultBrush");
        var chartView = new Viewbox { Stretch = Stretch.Fill, Height = ChartHeight, Child = chart, Margin = new(0, 6, 0, 8) };
        AutomationProperties.SetName(_bar, Title);
        AutomationProperties.SetName(chartView, L("ArchiveProgressGraph", "圧縮速度の推移"));
        _cancel.Content = L("Cancel", "キャンセル");
        var footer = new Border { Child = _cancel, Padding = new(24, 12, 24, 16), Margin = new(-24, 12, -24, -20) };
        footer.SetResourceReference(StyleProperty, "DialogFooterStyle");
        var panel = new StackPanel
        {
            Margin = new(24, 16, 24, 20),
            Children = { archiveName, _status, _bar, _current, _files, _bytes, _speed, chartView, _time, encryption, footer }
        };
        var layout = new DockPanel { Children = { titleBar, panel } };
        layout.SetResourceReference(StyleProperty, "DialogContentSurfaceStyle");
        SetResourceReference(ForegroundProperty, "TextFillColorPrimaryBrush");
        Content = layout;
    }

    internal async Task<string[]> RunAsync(string[] paths, ArchiveCreation.Options options)
    {
        using var cancellation = new CancellationTokenSource();
        var progress = new ArchiveCompressionProgress();
        var timer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher) { Interval = TimeSpan.FromMilliseconds(150) };
        var owner = Owner;
        bool finished = false;

        void Cancel()
        {
            if (cancellation.IsCancellationRequested) return;
            cancellation.Cancel();
            _status.Text = L("ArchiveProgressCancelling", "キャンセルしています…");
            _cancel.IsEnabled = false;
        }

        void OwnerClosed(object? sender, EventArgs e) => Cancel();
        _cancel.Click += (_, _) => Cancel();
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape) return;
            e.Handled = true;
            Cancel();
        };
        Closing += (_, e) =>
        {
            if (finished) return;
            e.Cancel = true;
            Cancel();
        };
        timer.Tick += (_, _) => Render(progress.GetSnapshot(), cancellation.IsCancellationRequested);
        _clock.Start();
        Render(progress.GetSnapshot(), false);
        Show();
        if (owner != null) owner.Closed += OwnerClosed;
        _cancel.Focus();
        timer.Start();
        try
        {
            var output = await Task.Run(() => ArchiveCreation.Create(paths, options, progress, cancellation.Token));
            _bar.IsIndeterminate = false;
            _bar.Value = 100;
            return output;
        }
        finally
        {
            if (owner != null) owner.Closed -= OwnerClosed;
            timer.Stop();
            finished = true;
            if (IsLoaded) Close();
        }
    }

    private void Render(ArchiveCompressionProgress.Snapshot snapshot, bool cancelling)
    {
        var elapsed = _clock.Elapsed;
        bool enumerating = snapshot.Stage == ArchiveCompressionProgress.Phase.Enumerating;
        bool finalizing = snapshot.Stage == ArchiveCompressionProgress.Phase.Finalizing;
        double interval = (elapsed - _sampleTime).TotalSeconds;
        if (interval >= 0.30 && !enumerating)
        {
            double sample = (snapshot.InputBytes - _sampleBytes) / interval;
            _rate += (sample - _rate) * (1 - Math.Exp(-interval / 1.2));
            _sampleTime = elapsed;
            _sampleBytes = snapshot.InputBytes;
            DrawRate(_rate);
        }
        else if (enumerating) _sampleTime = elapsed;

        var fraction = snapshot.TotalBytes > 0 ? (double)snapshot.InputBytes / snapshot.TotalBytes :
            snapshot.TotalFiles > 0 ? (double)snapshot.FilesRead / snapshot.TotalFiles : snapshot.DirectoryProgress;
        int percent = Math.Clamp((int)(100 * fraction), 0, 99);
        _bar.IsIndeterminate = enumerating;
        _bar.Value = percent;
        if (!cancelling)
            _status.Text = enumerating ? L("ArchiveProgressEnumerating", "ファイルを確認しています…")
                : finalizing ? L("ArchiveProgressFinalizing", "{0} を確定しています…", _formatName) + $" {percent}%"
                : percent.ToString() + "%";

        _current.Text = snapshot.CurrentFile ?? (snapshot.ActiveFiles > 1
            ? L("ArchiveProgressParallel", "{0:N0} ファイルを並列で処理中", snapshot.ActiveFiles) : "—");
        _current.ToolTip = snapshot.CurrentFile;
        _files.Text = L("ArchiveProgressFiles", "読み取り済みファイル {0} / {1}",
            enumerating ? "—" : snapshot.FilesRead.ToString("N0"), enumerating ? "—" : snapshot.TotalFiles.ToString("N0"));
        _bytes.Text = L("ArchiveProgressBytes", "入力データ {0} / {1}",
            enumerating ? "—" : FormatBytes(snapshot.InputBytes), enumerating ? "—" : FormatBytes(snapshot.TotalBytes));
        _speed.Text = L("ArchiveProgressSpeed", "速度 {0}", _samples == 0
            ? "—" : L("ArchiveProgressPerSecond", "{0}/秒", FormatBytes(_rate)));
        double seconds = _rate > 0 ? (snapshot.TotalBytes - snapshot.InputBytes) / _rate : 0;
        string remaining = !finalizing && !cancelling && seconds is > 0 and < 8640000
            ? Duration(TimeSpan.FromSeconds(seconds)) : "—";
        _time.Text = L("ArchiveProgressTime", "経過 {0}　残り {1}", Duration(elapsed), remaining);
    }

    private void DrawRate(double rate)
    {
        _history[_nextSample] = rate;
        _nextSample = (_nextSample + 1) % _history.Length;
        _samples = Math.Min(_samples + 1, _history.Length);
        double peak = Math.Max(1, _history.Max());
        int firstSample = (_nextSample + _history.Length - _samples) % _history.Length;
        var geometry = new StreamGeometry();
        using (var path = geometry.Open())
        {
            double spacing = LastPointX / (_history.Length - 1);
            double left = spacing * (_history.Length - _samples);
            var baseline = new Point(left, ChartHeight);
            // The edges to and along the baseline close the fill without adding a stroke.
            path.BeginFigure(baseline, isFilled: true, isClosed: false);
            for (int i = 0; i < _samples; i++)
            {
                double sample = _history[(firstSample + i) % _history.Length];
                double x = spacing * (_history.Length - _samples + i);
                path.LineTo(new Point(x, 58 - 55 * sample / peak), isStroked: i > 0, isSmoothJoin: false);
            }
            path.LineTo(new Point(LastPointX, ChartHeight), isStroked: false, isSmoothJoin: false);
            path.LineTo(baseline, isStroked: false, isSmoothJoin: false);
        }
        geometry.Freeze();
        _graph.UpdateGeometry(geometry);
    }

    private sealed class RateGraph : FrameworkElement
    {
        internal static readonly DependencyProperty StrokeProperty = RegisterBrush("Stroke");
        internal static readonly DependencyProperty ThemeBrushProperty = RegisterBrush("ThemeBrush");
        internal static readonly DependencyProperty SurfaceBrushProperty = RegisterBrush("SurfaceBrush");

        private static DependencyProperty RegisterBrush(string name) => DependencyProperty.Register(
            name, typeof(Brush), typeof(RateGraph), new FrameworkPropertyMetadata(
                null, FrameworkPropertyMetadataOptions.AffectsRender, (element, _) => ((RateGraph)element).UpdateBrushes()));

        private StreamGeometry? _geometry;
        private LinearGradientBrush? _fill;
        private Pen? _outline;

        internal void UpdateGeometry(StreamGeometry geometry)
        {
            _geometry = geometry;
            InvalidateVisual();
        }

        private void UpdateBrushes()
        {
            var stroke = GetValue(StrokeProperty) as SolidColorBrush;
            var theme = GetValue(ThemeBrushProperty) as SolidColorBrush;
            var surface = GetValue(SurfaceBrushProperty) as SolidColorBrush;
            _outline = null;
            _fill = null;
            if (stroke == null) return;

            Color color = theme?.Color ?? stroke.Color;
            // Neutral window palettes keep the system accent.
            if (color.R == color.G && color.G == color.B) color = stroke.Color;
            if (surface != null) color = ThemeColor.EnsureIndicatorContrast(color, surface.Color);

            _outline = new Pen(new SolidColorBrush(color), 2) { LineJoin = PenLineJoin.Round };
            _outline.Freeze();
            _fill = new LinearGradientBrush
            {
                StartPoint = new Point(0, 0),
                EndPoint = new Point(0, 1),
                GradientStops =
                {
                    new GradientStop(Color.FromArgb(107, color.R, color.G, color.B), 0),
                    new GradientStop(Color.FromArgb(51, color.R, color.G, color.B), 0.5),
                    new GradientStop(Color.FromArgb(0, color.R, color.G, color.B), 1)
                }
            };
            _fill.Freeze();
        }

        protected override void OnRender(DrawingContext drawingContext)
        {
            if (_geometry != null)
                drawingContext.DrawGeometry(_fill, _outline, _geometry);
        }
    }

    private static string Duration(TimeSpan time) => $"{(long)time.TotalHours:00}:{time.Minutes:00}:{time.Seconds:00}";

    private static string FormatBytes(double value)
    {
        string[] units = ["B", "KiB", "MiB", "GiB", "TiB", "PiB"];
        int index = 0;
        while (value >= 1024 && index < units.Length - 1)
        {
            value /= 1024;
            index++;
        }
        return $"{value.ToString(index == 0 ? "N0" : "N1")} {units[index]}";
    }

    private static string L(string key, string fallback, params object[] args) => LocalizationHelper.GetString(key, fallback, args);
}
