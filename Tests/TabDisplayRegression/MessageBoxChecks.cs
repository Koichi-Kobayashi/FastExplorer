using System.Reflection;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

internal static partial class Program
{
    private static void CheckMessageBoxPresentation(Application app, string theme)
    {
        if (theme == "Dark") FastExplorer.App.ResetToDefaultDarkThemeColors();
        else
        {
            FastExplorer.App.ApplyThemeColorFromSettings(new FastExplorer.Services.WindowSettings
            {
                ThemeColorCode = "#CAE2F4", ThemeSecondaryColorCode = "#EFF6FC"
            });
            app.Resources["TextFillColorPrimaryBrush"] = Brushes.Black;
        }
        // This harness uses Application rather than App, so its startup theme
        // initialization must be performed explicitly.
        app.Resources.Remove("ControlStrokeColorDefaultBrush");
        UpdateDialogPalette(app);
        CheckContentDialogPresentation(app, theme);
        CheckMessageBoxTitles();
        var originalMain = app.MainWindow;
        var root = new Window { Style = new Style(typeof(Window)), Width = 900, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
        var nested = new Window { Style = new Style(typeof(Window)), Width = 300, Height = 200, Left = -9900, Top = -9900, ShowInTaskbar = false };
        var background = app.Resources["ApplicationBackgroundBrush"];
        var foreground = app.Resources["TextFillColorPrimaryBrush"];
        var show = typeof(FastExplorer.App).Assembly.GetType("FastExplorer.Helpers.MessageBoxPresentation")!
            .GetMethod("ShowCenteredAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        try
        {
            root.Show(); nested.Owner = root; nested.Show(); app.MainWindow = root; Pump();
            foreach (var ownerKind in new[] { "root", "nested", "implicit" })
            foreach (var choice in new[] { MessageBoxButton.Primary, MessageBoxButton.Secondary, MessageBoxButton.Close })
            {
                var box = new MessageBox
                {
                    Owner = ownerKind == "implicit" ? null : ownerKind == "nested" ? nested : root,
                    Title = FastExplorer.Helpers.LocalizationHelper.GetString("Confirmation"), Content = "日本語・長いメッセージのテーマと位置を確認します。",
                    PrimaryButtonText = "はい", SecondaryButtonText = "すべて", CloseButtonText = "いいえ",
                    DefaultFocusedButton = MessageBoxButton.Close
                };
                Exception? failure = null;
                var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(50) };
                timer.Tick += (_, _) =>
                {
                    timer.Stop();
                    try
                    {
                        Assert(box.Title == "Fast Explorer - " + FastExplorer.Helpers.LocalizationHelper.GetString("Confirmation"), "Shared presentation brands generic title");
                        Assert(box.Owner == root && box.WindowStartupLocation == WindowStartupLocation.CenterOwner, theme + ownerKind + ": root application owns the dialog");
                        Assert(Math.Abs(box.Left + box.ActualWidth / 2 - root.Left - root.ActualWidth / 2) < 3 &&
                            Math.Abs(box.Top + box.ActualHeight / 2 - root.Top - root.ActualHeight / 2) < 3, "Sized message box is centred on the application");
                        if (ownerKind == "root" && choice == MessageBoxButton.Primary)
                            SaveDialogSurface(box, "message-box-" + theme);
                        var custom = new SolidColorBrush(Color.FromRgb(221, 237, 249));
                        app.Resources["ApplicationBackgroundBrush"] = custom; UpdateDialogPalette(app);
                        Assert(ReferenceEquals(box.Background, custom), "Application colour applies through live resource lookup");
                        var customText = new SolidColorBrush(Colors.DarkSlateGray);
                        app.Resources["TextFillColorPrimaryBrush"] = customText;
                        Assert(ReferenceEquals(box.Foreground, customText), "Application text colour updates");
                        CheckDialogSurfaceParts(app, box, true);
                        var title = (SolidColorBrush)app.FindResource("DialogTitleBarBackgroundBrush");
                        Assert(title.Color.R < custom.Color.R, "Caption is darker than the selected body colour");
                        Assert(box.DefaultFocusedButton == MessageBoxButton.Close && box.SecondaryButtonText == "すべて", "Confirmation choices and safe default are preserved");
                        app.Resources["ApplicationBackgroundBrush"] = background; UpdateDialogPalette(app);
                        app.Resources["TextFillColorPrimaryBrush"] = foreground;
                        Assert(ReferenceEquals(box.Background, background) && ReferenceEquals(box.Foreground, foreground), "Current Light or Dark colours restored live");
                    }
                    catch (Exception ex) { failure = ex; }
                    finally { box.TemplateButtonCommand.Execute(choice); }
                };
                timer.Start();
                var result = ((Task<MessageBoxResult>)show.Invoke(null, [box])!).GetAwaiter().GetResult();
                if (failure is not null) throw failure;
                var expected = choice == MessageBoxButton.Primary ? MessageBoxResult.Primary
                    : choice == MessageBoxButton.Secondary ? MessageBoxResult.Secondary : MessageBoxResult.None;
                Assert(result == expected, "Shared presentation preserves " + choice + " button result");
                Console.WriteLine("PASS message box " + theme + " / " + ownerKind + " / " + choice);
            }
        }
        finally
        {
            app.Resources["ApplicationBackgroundBrush"] = background; UpdateDialogPalette(app);
            app.Resources["TextFillColorPrimaryBrush"] = foreground;
            nested.Close(); root.Close(); app.MainWindow = originalMain;
        }
    }

    private static void CheckContentDialogPresentation(Application app, string theme)
    {
        var host = new Wpf.Ui.Controls.ContentDialogHost();
        var window = new Window { Content = host, Width = 800, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
        var background = app.Resources["ApplicationBackgroundBrush"];
        var foreground = app.Resources["TextFillColorPrimaryBrush"];
        var dialog = new Wpf.Ui.Controls.ContentDialog(host) { Title = "Fast Explorer - エラー", Content = "フォルダーの作成に失敗しました。", CloseButtonText = "閉じる" };
        var show = typeof(FastExplorer.App).Assembly.GetType("FastExplorer.Helpers.ContentDialogPresentation")!
            .GetMethod("ShowThemedAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        try
        {
            window.Show(); Pump();
            var shown = (Task<Wpf.Ui.Controls.ContentDialogResult>)show.Invoke(null, [dialog])!;
            Pump();
            Assert(ReferenceEquals(dialog.Background, app.FindResource("ApplicationBackgroundBrush")), theme + ": error ContentDialog uses application background");
            CheckDialogSurfaceParts(app, dialog, false);
            SaveDialogSurface(dialog, "content-dialog-" + theme);
            var custom = new SolidColorBrush(Color.FromRgb(180, 215, 230));
            var text = new SolidColorBrush(Colors.DarkSlateGray);
            app.Resources["ApplicationBackgroundBrush"] = custom; UpdateDialogPalette(app);
            app.Resources["TextFillColorPrimaryBrush"] = text;
            Pump();
            CheckDialogSurfaceParts(app, dialog, false);
            Assert(ReferenceEquals(dialog.Background, custom) && ReferenceEquals(dialog.Foreground, text), "Open error ContentDialog follows live colour changes");
            dialog.Hide(); Await(shown);
            Console.WriteLine("PASS content dialog " + theme);
        }
        finally
        {
            dialog.Hide(); window.Close();
            app.Resources["ApplicationBackgroundBrush"] = background; UpdateDialogPalette(app);
            app.Resources["TextFillColorPrimaryBrush"] = foreground;
        }
    }

    private static void SaveDialogSurface(FrameworkElement visual, string name)
    {
        visual.UpdateLayout();
        var bitmap = new System.Windows.Media.Imaging.RenderTargetBitmap(
            (int)Math.Ceiling(visual.ActualWidth), (int)Math.Ceiling(visual.ActualHeight), 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
        encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
        var directory = System.IO.Path.Combine(System.IO.Directory.GetCurrentDirectory(), "logs", "dialog-surfaces");
        System.IO.Directory.CreateDirectory(directory);
        using var stream = System.IO.File.Create(System.IO.Path.Combine(directory, name + ".png"));
        encoder.Save(stream);
    }

    private static void UpdateDialogPalette(Application app)
    {
        var brush = (SolidColorBrush)app.FindResource("ApplicationBackgroundBrush");
        typeof(FastExplorer.App).Assembly.GetType("FastExplorer.Helpers.DialogSurfaces")!
            .GetMethod("UpdatePalette", BindingFlags.NonPublic | BindingFlags.Static)!
            .Invoke(null, [app.Resources, brush.Color]);
    }

    private static void CheckDialogSurfaceParts(Application app, System.Windows.Controls.Control dialog, bool message)
    {
        var part = (FrameworkElement)dialog.Template.FindName(message ? "ContentPresenter" : "PART_ContentScroll", dialog)!;
        var grid = (System.Windows.Controls.Grid)VisualTreeHelper.GetParent(part);
        if (!message) grid = (System.Windows.Controls.Grid)VisualTreeHelper.GetParent(grid);
        var borders = grid.Children.OfType<System.Windows.Controls.Border>().ToArray();
        var footer = borders.Single(b => System.Windows.Controls.Grid.GetRow(b) == (message ? 2 : 1));
        Assert(ReferenceEquals(footer.Background, app.FindResource("DialogFooterBackgroundBrush")), "Footer follows the live shared surface");
        Assert(ReferenceEquals(footer.BorderBrush, app.FindResource("ControlStrokeColorDefaultBrush")), "Footer uses the theme separator");
        var overlay = borders.Single(b => System.Windows.Controls.Grid.GetRow(b) == 0);
        Assert(System.Windows.Controls.Grid.GetRowSpan(overlay) == 1, "Caption overlay does not cover the body");
        Assert(ReferenceEquals(overlay.Background, app.FindResource(message ? "DialogTitleBarBackgroundBrush" : "ApplicationBackgroundBrush")), "Upper surface follows the live theme");
    }
}
