using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;
using FastExplorer.Views.Windows;

internal static class SettingsLayoutRegression
{
    internal static void Run(WindowSettingsService service, Window owner, Action<bool, string> assert)
    {
        var app = Application.Current;
        var original = app.Resources.MergedDictionaries.ToArray();
        const string backgroundKey = "ApplicationBackgroundBrush";
        bool hadBackground = app.Resources.Keys.Cast<object>().Contains(backgroundKey);
        object? originalBackground = hadBackground ? app.Resources[backgroundKey] : null;
        string language = LocalizationHelper.CurrentLanguageCode;
        PresentationTraceSources.Refresh();
        var source = PresentationTraceSources.AnimationSource;
        var level = source.Switch.Level;
        using var output = new StringWriter();
        using var listener = new TextWriterTraceListener(output);
        source.Listeners.Add(listener); source.Switch.Level = SourceLevels.Warning;
        try
        {
            LocalizationHelper.CurrentLanguageCode = "ja-JP";
            foreach (string theme in new[] { "Light", "Dark" })
            {
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                app.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/ControlAnimationStyles.xaml") });
                app.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/DialogStyles.xaml") });
                // 旧罫線色とほぼ同じグレーのカラーテーマを実画面にも適用する。
                if (theme == "Light") app.Resources[backgroundKey] = new SolidColorBrush(Color.FromRgb(225, 225, 225));
                else app.Resources.Remove(backgroundKey);
                var vm = new SettingsViewModel(service);
                var window = new SettingsWindow(vm) { Owner = owner, ShowInTaskbar = false, Left = -15000, Top = -15000, WindowStartupLocation = WindowStartupLocation.Manual };
                try
                {
                    window.Show(); Settle();
                    var frame = (Frame)window.FindName("SettingsContentFrame");
                    assert(frame.Content is GeneralSettingsPage, "Settings must start on General.");
                    assert(window.FindName("TagsNavItem") != null && window.FindName("OtherNavItem") == null, "Tags remain available and the empty Other category is removed.");
                    var pages = new (string Name, Type Type, int Sections)[] {
                        ("General", typeof(GeneralSettingsPage), 4), ("Appearance", typeof(AppearanceSettingsPage), 5),
                        ("FileList", typeof(FileListSettingsPage), 8), ("Home", typeof(HomeSettingsPage), 3),
                        ("ContextMenu", typeof(ContextMenuSettingsPage), 2), ("About", typeof(AboutSettingsPage), 2)
                    };
                    foreach (var (name, type, sections) in pages)
                    {
                        var button = (ButtonBase)window.FindName(name + "NavItem");
                        button.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent)); Settle();
                        assert(frame.Content.GetType() == type, name + " must navigate via the normal Click event (including keyboard activation).");
                        var page = (UserControl)frame.Content;
                        var panel = (StackPanel)page.FindName("RootPanel");
                        assert(panel.Children.OfType<HeaderedContentControl>().Count() == sections, name + " must group settings with shared section boundaries.");
                        assert(panel.Children.OfType<HeaderedContentControl>().All(section => VisualTreeHelper.GetChildrenCount(section) > 0), "Section templates must be applied.");
                        foreach (var section in panel.Children.OfType<HeaderedContentControl>())
                        {
                            var divider = (Border)VisualTreeHelper.GetChild(section, 0);
                            var stroke = (SolidColorBrush)divider.BorderBrush;
                            var backgrounds = theme == "Light"
                                ? FastExplorer.Models.ThemeColor.GetDefaultThemeColors().Select(color => ((SolidColorBrush)color.Color).Color)
                                : new[] { ((SolidColorBrush)window.FindResource("ApplicationBackgroundBrush")).Color };
                            foreach (var background in backgrounds)
                                assert(Contrast(stroke, background) >= 3, name + ": カラーテーマでも罫線と背景のコントラストを3以上にする。");
                            assert(divider.SnapsToDevicePixels && divider.UseLayoutRounding && divider.BorderThickness.Top == 1,
                                name + ": 罫線を画素境界に合わせて鮮明に表示する。");
                        }
                        if (name == "General") assert(page.FindName("AddContextMenuFavoriteButton") == null && page.FindName("DateFormatComboBox") == null, "General must only hold application-wide options.");
                        if (name == "FileList")
                        {
                            var dates = (ComboBox)page.FindName("DateFormatComboBox"); dates.SelectedIndex = (int)DateFormatType.Universal; Settle();
                            assert(service.GetSettings().DateFormat == DateFormatType.Universal, "The moved date setting must still persist.");
                            assert(page.FindName("BackgroundTabRefreshModeComboBox") != null, "Background refresh belongs with tabs.");
                        }
                        if (name == "Home")
                        {
                            var section = panel.Children.OfType<HeaderedContentControl>().First();
                            var toggle = ((StackPanel)section.Content).Children.OfType<ToggleButton>().Single();
                            toggle.SetCurrentValue(ToggleButton.IsCheckedProperty, false); toggle.GetBindingExpression(ToggleButton.IsCheckedProperty)!.UpdateSource();
                            assert(!service.GetSettings().IsQuickAccessWidgetEnabled, "The moved widget setting must still persist.");
                        }
                        Capture(window, name + "-" + theme);
                    }
                    ((ButtonBase)window.FindName("FileListNavItem")).RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent)); Settle();
                    assert(((ComboBox)((UserControl)frame.Content).FindName("DateFormatComboBox")).SelectedIndex == (int)DateFormatType.Universal, "Cached pages must keep edited values after navigation.");
                    source.Flush(); listener.Flush();
                    assert(string.IsNullOrWhiteSpace(output.ToString()), "Opening and switching settings pages must not emit animation warnings: " + output);
                }
                finally { window.Close(); }
            }
        }
        finally
        {
            source.Listeners.Remove(listener); source.Switch.Level = level;
            app.Resources.MergedDictionaries.Clear(); foreach (var resource in original) app.Resources.MergedDictionaries.Add(resource);
            if (hadBackground) app.Resources[backgroundKey] = originalBackground;
            else app.Resources.Remove(backgroundKey);
            LocalizationHelper.CurrentLanguageCode = language;
        }
    }

    private static double Contrast(SolidColorBrush stroke, Color background)
    {
        double alpha = stroke.Color.A / 255.0 * stroke.Opacity;
        double Linear(double channel) => channel <= 0.04045 ? channel / 12.92 : Math.Pow((channel + 0.055) / 1.055, 2.4);
        double Luminance(double r, double g, double b) => 0.2126 * Linear(r / 255) + 0.7152 * Linear(g / 255) + 0.0722 * Linear(b / 255);
        double line = Luminance(stroke.Color.R * alpha + background.R * (1 - alpha),
            stroke.Color.G * alpha + background.G * (1 - alpha), stroke.Color.B * alpha + background.B * (1 - alpha));
        double fill = Luminance(background.R, background.G, background.B);
        return (Math.Max(line, fill) + 0.05) / (Math.Min(line, fill) + 0.05);
    }

    private static void Settle()
    {
        var frame = new DispatcherFrame();
        var timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(250) };
        timer.Tick += (_, _) => { timer.Stop(); frame.Continue = false; };
        timer.Start(); Dispatcher.PushFrame(frame);
    }

    private static void Capture(Window window, string name)
    {
        string? directory = Environment.GetEnvironmentVariable("FASTEXPLORER_SETTINGS_PREVIEW_DIR");
        if (string.IsNullOrWhiteSpace(directory)) return;
        Directory.CreateDirectory(directory);
        window.UpdateLayout();
        var bitmap = new RenderTargetBitmap((int)window.ActualWidth, (int)window.ActualHeight, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(window);
        var png = new PngBitmapEncoder(); png.Frames.Add(BitmapFrame.Create(bitmap));
        using var stream = File.Create(Path.Combine(directory, name + ".png")); png.Save(stream);
    }
}
