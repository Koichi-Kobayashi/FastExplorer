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
                        var custom = new SolidColorBrush(Color.FromRgb(221, 237, 249));
                        app.Resources["ApplicationBackgroundBrush"] = custom;
                        Assert(ReferenceEquals(box.Background, custom), "Application colour applies through live resource lookup");
                        var customText = new SolidColorBrush(Colors.DarkSlateGray);
                        app.Resources["TextFillColorPrimaryBrush"] = customText;
                        Assert(ReferenceEquals(box.Foreground, customText), "Application text colour updates");
                        Assert(ReferenceEquals(box.Resources["MessageBoxTopOverlay"], Brushes.Transparent), "Stock overlay does not hide application colour");
                        Assert(box.DefaultFocusedButton == MessageBoxButton.Close && box.SecondaryButtonText == "すべて", "Confirmation choices and safe default are preserved");
                        app.Resources["ApplicationBackgroundBrush"] = background;
                        app.Resources["TextFillColorPrimaryBrush"] = foreground;
                        Assert(ReferenceEquals(box.Background, background) && ReferenceEquals(box.Foreground, foreground), "Current Light or Dark colours restored live");
                    }
                    catch (Exception ex) { failure = ex; }
                    finally { box.TemplateButtonCommand.Execute(MessageBoxButton.Secondary); }
                };
                timer.Start();
                var result = ((Task<MessageBoxResult>)show.Invoke(null, [box])!).GetAwaiter().GetResult();
                if (failure is not null) throw failure;
                Assert(result == MessageBoxResult.Secondary, "Shared presentation preserves button result");
                Console.WriteLine("PASS message box " + theme + " / " + ownerKind);
            }
        }
        finally
        {
            app.Resources["ApplicationBackgroundBrush"] = background;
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
            Assert(ReferenceEquals(dialog.Resources["ContentDialogTopOverlay"], Brushes.Transparent), "Error dialog overlay leaves theme colour visible");
            var custom = new SolidColorBrush(Color.FromRgb(180, 215, 230));
            var text = new SolidColorBrush(Colors.DarkSlateGray);
            app.Resources["ApplicationBackgroundBrush"] = custom;
            app.Resources["TextFillColorPrimaryBrush"] = text;
            Pump();
            Assert(ReferenceEquals(dialog.Background, custom) && ReferenceEquals(dialog.Foreground, text), "Open error ContentDialog follows live colour changes");
            dialog.Hide(); Await(shown);
            Console.WriteLine("PASS content dialog " + theme);
        }
        finally
        {
            dialog.Hide(); window.Close();
            app.Resources["ApplicationBackgroundBrush"] = background;
            app.Resources["TextFillColorPrimaryBrush"] = foreground;
        }
    }
}
