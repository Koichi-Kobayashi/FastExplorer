using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Windows;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;
using ProgressBar = System.Windows.Controls.ProgressBar;

internal static partial class Program
{
    [DllImport("dwmapi.dll")]
    private static extern int DwmGetWindowAttribute(nint window, int attribute, out int value, int size);

    [DllImport("user32.dll")]
    private static extern nint SetActiveWindow(nint window);

    private static void CheckProgressDialogTheme(WindowSettingsService service, string theme)
    {
        const string brushKey = "FileDetailsBackgroundBrush";
        const string captionBrushKey = "TabAndNavigationBackgroundBrush";
        const string footerBrushKey = "FileDetailsHeaderBackgroundBrush";
        var settings = new SettingsWindow(new SettingsViewModel(service)) { ShowInTaskbar = false };
        try
        {
            settings.Show();
            Pump();
            ApplicationThemeManager.Apply(Enum.Parse<ApplicationTheme>(theme), updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(service.GetSettings());
            var settingsRoot = (Panel)settings.Content;
            var settingsFrame = (Control)settings.FindName("SettingsContentFrame");
            var settingsTitleBar = (TitleBar)settings.FindName("TitleBar");
            foreach (var backdrop in new[] { WindowBackdropType.None, WindowBackdropType.Mica })
            {
                var update = new StoreUpdateProgressDialog(settings, "Update test", "Cancel");
                var archive = new ArchiveProgressDialog(settings, new ArchiveCreation.Options("Test", ArchiveCreation.Format.Zip));
                foreach (var dialog in new FluentWindow[] { update, archive })
                {
                    string scenario = $"{theme}/{backdrop}/{dialog.GetType().Name}";
                    try
                    {
                        Assert(dialog.WindowBackdropType == WindowBackdropType.None, "Progress dialog uses its original native backdrop default");
                        dialog.WindowBackdropType = backdrop;
                        dialog.Show();
                        const int systemBackdropAttribute = 38; // DWMWA_SYSTEMBACKDROP_TYPE
                        int expectedBackdrop = backdrop == WindowBackdropType.Mica ? 2 : 1; // DWMSBT_MAINWINDOW / DWMSBT_NONE
                        var dialogHandle = new WindowInteropHelper(dialog).Handle;
                        int result = DwmGetWindowAttribute(dialogHandle,
                            systemBackdropAttribute, out int nativeBackdrop, sizeof(int));
                        Assert(result == 0 && nativeBackdrop == expectedBackdrop, scenario + ": DWM backdrop applied");
                        // Switch activation between the two windows on the test's own UI thread.
                        SetActiveWindow(dialogHandle);
                        Pump();
                        CheckSurface(true);
                        SetActiveWindow(new WindowInteropHelper(settings).Handle);
                        Pump();
                        CheckSurface(false);

                        var original = Application.Current.FindResource(brushKey);
                        var originalCaption = Application.Current.FindResource(captionBrushKey);
                        var originalFooter = Application.Current.FindResource(footerBrushKey);
                        try
                        {
                            Application.Current.Resources[brushKey] = new SolidColorBrush(Colors.SlateGray);
                            Application.Current.Resources[captionBrushKey] = new SolidColorBrush(Colors.SteelBlue);
                            Application.Current.Resources[footerBrushKey] = new SolidColorBrush(Colors.SlateBlue);
                            Pump();
                            CheckSurface(false);
                        }
                        finally
                        {
                            Application.Current.Resources[brushKey] = original;
                            Application.Current.Resources[captionBrushKey] = originalCaption;
                            Application.Current.Resources[footerBrushKey] = originalFooter;
                        }

                        void CheckSurface(bool active)
                        {
                            var brush = (SolidColorBrush)Application.Current.FindResource(brushKey);
                            var root = (Panel)dialog.Content;
                            Assert(dialog.IsActive == active && settings.IsActive != active, scenario + ": native activation state");
                            Assert(ReferenceEquals(root.Background, brush) && ReferenceEquals(settingsRoot.Background, brush) &&
                                ReferenceEquals(settingsFrame.Background, brush), scenario + ": shared live content brush");
                            var captionBrush = (SolidColorBrush)Application.Current.FindResource(captionBrushKey);
                            var titleBar = Descendants<TitleBar>(root).Single();
                            Assert(ReferenceEquals(titleBar.Background, captionBrush) &&
                                ReferenceEquals(settingsTitleBar.Background, captionBrush), scenario + ": shared live caption brush");
                            var footerStyle = Application.Current.FindResource("DialogFooterStyle");
                            var footer = Descendants<Border>(root).Single(border => ReferenceEquals(border.Style, footerStyle));
                            Assert(ReferenceEquals(footer.Background, Application.Current.FindResource(footerBrushKey)),
                                scenario + ": shared live footer brush");

                            // Sample the body beside the progress bar, clear of text and controls.
                            var progress = Descendants<ProgressBar>(root).Single();
                            var bitmap = new RenderTargetBitmap((int)Math.Ceiling(root.ActualWidth), (int)Math.Ceiling(root.ActualHeight),
                                96, 96, PixelFormats.Pbgra32);
                            bitmap.Render(root);
                            CheckPixel(progress, 4, brush.Color, "body");
                            CheckPixel(titleBar, (int)root.ActualWidth / 2, captionBrush.Color, "caption");

                            void CheckPixel(FrameworkElement element, int x, Color expectedColor, string area)
                            {
                                int y = (int)element.TranslatePoint(new Point(0, element.ActualHeight / 2), root).Y;
                                var pixel = new byte[4];
                                bitmap.CopyPixels(new Int32Rect(x, y, 1, 1), pixel, 4, 0);
                                Assert(pixel.AsSpan().SequenceEqual(new[] { expectedColor.B, expectedColor.G, expectedColor.R, expectedColor.A }),
                                    scenario + $": {area} pixel matches settings (active={active})");
                            }
                        }
                        Console.WriteLine("PASS " + scenario + ": caption, body and footer, active/inactive and live palette");
                    }
                    finally { dialog.Close(); }
                }
            }
        }
        finally { settings.Close(); Pump(); }
    }
}
