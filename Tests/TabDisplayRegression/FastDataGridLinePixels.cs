using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;
using Wpf.Ui.Appearance;

internal static partial class Program
{
    private static void CheckFastGridGridLinePixels(Window window, FrameworkElement trial, WindowSettingsService service)
    {
        var settings = new FileListSettingsPage(new SettingsViewModel(service));
        settings.Measure(new Size(800, 720));
        settings.Arrange(new Rect(0, 0, 800, 720));
        settings.UpdateLayout();
        var horizontal = Find(nameof(SettingsViewModel.ShowHorizontalGridLines));
        var vertical = Find(nameof(SettingsViewModel.ShowVerticalGridLines));
        var type = trial.GetType();
        var surface = (FrameworkElement)type.GetProperty("Surface", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(trial)!;
        type.GetMethod("ScrollToOffsets")!.Invoke(trial, [0d, 0d]);
        window.UpdateLayout();
        Pump();
        var previous = (horizontal.IsChecked == true, vertical.IsChecked == true);
        var originalTheme = ApplicationThemeManager.GetAppTheme();
        var cell = (Rect)type.GetMethod("GetVisibleCellBounds")!.Invoke(trial, [0, 0])!;
        var horizontalPoint = new Point(cell.Right - 80, cell.Bottom - 0.5);
        var verticalPoint = new Point(cell.Right - 0.5, cell.Top + 4);
        try
        {
            CheckLines();
            ApplicationThemeManager.Apply(ApplicationTheme.Dark, updateAccent: false);
            FastExplorer.App.ResetToDefaultDarkThemeColors();
            Pump();
            CheckLines();
        }
        finally
        {
            Set(previous.Item1, previous.Item2);
            ApplicationThemeManager.Apply(originalTheme, updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(service.GetSettings());
            Pump();
        }

        void CheckLines()
        {
            Set(false, false);
            var off = Capture();
            Set(true, false);
            var horizontalOnly = Capture();
            Set(false, true);
            var verticalOnly = Capture();
            Set(true, true);
            var both = Capture();
            Set(false, false);
            var restored = Capture();
            int hr = Difference(off.Horizontal, horizontalOnly.Horizontal);
            int vr = Difference(off.Vertical, verticalOnly.Vertical);
            Console.WriteLine($"GRIDLINES {ApplicationThemeManager.GetAppTheme()}: ΔH={hr}, ΔV={vr}");
            Assert(hr >= 24 && vr >= 24, "Both grid lines must be visibly distinct on the real trial theme.");
            Assert(horizontalOnly.Vertical == off.Vertical && verticalOnly.Horizontal == off.Horizontal,
                "The two checkboxes control different lines in the rendered list.");
            Assert(both.Horizontal == horizontalOnly.Horizontal && both.Vertical == verticalOnly.Vertical &&
                restored == off, "Both lines are drawn together and disappear when switched off.");
        }

        CheckBox Find(string property) => Descendants<CheckBox>(settings).Single(box =>
            box.GetBindingExpression(ToggleButton.IsCheckedProperty)?.ParentBinding.Path.Path == $"ViewModel.{property}");

        void Set(bool horizontalOn, bool verticalOn)
        {
            Toggle(horizontal, horizontalOn);
            Toggle(vertical, verticalOn);
            Pump();
            var value = service.GetSettings();
            Assert(value.ShowHorizontalGridLines == horizontalOn && value.ShowVerticalGridLines == verticalOn,
                "The actual File List checkboxes update the shared settings service.");
        }

        static void Toggle(CheckBox box, bool desired)
        {
            if (box.IsChecked != desired)
                typeof(ToggleButton).GetMethod("OnToggle", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(box, null);
        }

        (Color Horizontal, Color Vertical) Capture()
        {
            var dpi = VisualTreeHelper.GetDpi(surface);
            var bitmap = new RenderTargetBitmap((int)Math.Ceiling(surface.ActualWidth * dpi.DpiScaleX),
                (int)Math.Ceiling(surface.ActualHeight * dpi.DpiScaleY), dpi.PixelsPerInchX, dpi.PixelsPerInchY, PixelFormats.Pbgra32);
            bitmap.Render(surface);
            return (Pixel(horizontalPoint), Pixel(verticalPoint));

            Color Pixel(Point point)
            {
                point = trial.TranslatePoint(point, surface);
                var data = new byte[4];
                bitmap.CopyPixels(new Int32Rect((int)(point.X * dpi.DpiScaleX), (int)(point.Y * dpi.DpiScaleY), 1, 1), data, 4, 0);
                return Color.FromArgb(data[3], data[2], data[1], data[0]);
            }
        }
        static int Difference(Color a, Color b) => Math.Max(Math.Abs(a.R - b.R), Math.Max(Math.Abs(a.G - b.G), Math.Abs(a.B - b.B)));
    }
}
