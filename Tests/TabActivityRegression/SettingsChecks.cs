using System.IO;
using System.Reflection;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Markup;
using System.Windows.Media.Imaging;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;

internal static partial class Program
{
    private static bool CanRefresh(ExplorerViewModel vm) => (bool)typeof(ExplorerViewModel)
        .GetProperty("IsAutomaticRefreshEnabled", Private)!.GetValue(vm)!;

    private static void CheckRefreshSettings()
    {
        var service = Settings("refresh-policy");
        var settings = new SettingsViewModel(service);
        Assert(settings.BackgroundTabRefreshMode == BackgroundTabRefreshMode.WhenManyTabs && settings.BackgroundTabRefreshThreshold == 5,
            "Existing settings must default to keeping fewer than five tabs updated.");
        var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: service);
        ExplorerTab Tab(int i)
        {
            var vm = Model("policy-" + i);
            return new ExplorerTab { ViewModel = vm, CurrentPath = vm.CurrentPath, Title = "policy-" + i, IsItemsLoaded = true };
        }
        var tabs = Enumerable.Range(0, 4).Select(Tab).ToList();
        foreach (var tab in tabs) owner.Tabs.Add(tab);
        owner.SelectedTab = tabs[0];
        var hidden = (CountingModel)tabs[1].ViewModel;
        Assert(!Visible(hidden) && CanRefresh(hidden), "A few hidden tabs must update without pretending to be visible.");
        int before = hidden.Reads; Run(Automatic(hidden));
        Assert(hidden.Reads == before + 1, "A few tabs must refresh in the background.");
        Call(hidden, "CleanupFileSystemWatcher");
        owner.SelectedTab = tabs[1]; Run(Task.Delay(700));
        Assert(hidden.Reads == before + 1, "A ready tab was unnecessarily refreshed again on selection.");
        owner.SelectedTab = tabs[0];

        var fifth = Tab(4); owner.Tabs.Add(fifth);
        Assert(!CanRefresh(hidden) && CanRefresh(tabs[0].ViewModel), "At the threshold, only hidden tabs must pause.");
        before = hidden.Reads; Run(Automatic(hidden)); Run(Task.Delay(150));
        Assert(hidden.Reads == before, "A hidden tab refreshed after reaching the configured threshold.");
        settings.BackgroundTabRefreshMode = BackgroundTabRefreshMode.AlwaysUpdate;
        Until(() => hidden.Reads > before); Run(Task.Delay(100));
        Assert(CanRefresh(hidden) && !Visible(hidden) && hidden.Reads == before + 1, "Always-update mode must resume pending work without selecting the tab.");
        Call(hidden, "CleanupFileSystemWatcher");
        settings.BackgroundTabRefreshMode = BackgroundTabRefreshMode.AlwaysPause;
        Assert(!CanRefresh(hidden) && !settings.IsBackgroundTabThresholdEnabled, "Always-pause mode must take precedence over the tab count.");
        settings.BackgroundTabRefreshThreshold = 6;
        settings.BackgroundTabRefreshMode = BackgroundTabRefreshMode.WhenManyTabs;
        Assert(CanRefresh(hidden) && settings.IsBackgroundTabThresholdEnabled, "A changed threshold must take effect immediately.");
        var sixth = Tab(5); owner.Tabs.Add(sixth);
        Assert(!CanRefresh(hidden), "The threshold must include the tab that reaches the limit.");
        before = hidden.Reads; Run(Automatic(hidden)); owner.Tabs.Remove(sixth);
        Until(() => hidden.Reads > before); Run(Task.Delay(100));
        Assert(CanRefresh(hidden) && hidden.Reads == before + 1, "Dropping below the limit must resume pending hidden work.");
        Assert(!CanRefresh(sixth.ViewModel), "A removed tab retained the owner's background-update policy.");
        settings.BackgroundTabRefreshMode = BackgroundTabRefreshMode.AlwaysUpdate;
        settings.BackgroundTabRefreshThreshold = 9;
        var reloaded = Settings("refresh-policy").GetSettings();
        Assert(reloaded.BackgroundTabRefreshMode == BackgroundTabRefreshMode.AlwaysUpdate && reloaded.BackgroundTabRefreshThreshold == 9,
            "Refresh mode and threshold must survive a settings reload.");

        var legacy = JsonSerializer.Deserialize<WindowSettings>("{}")!;
        var invalid = JsonSerializer.Deserialize<WindowSettings>("{\"BackgroundTabRefreshMode\":999,\"BackgroundTabRefreshThreshold\":-8}")!;
        Assert(legacy.BackgroundTabRefreshMode == BackgroundTabRefreshMode.WhenManyTabs && legacy.BackgroundTabRefreshThreshold == 5,
            "A settings file from an older version must retain the new defaults.");
        Assert(invalid.BackgroundTabRefreshMode == BackgroundTabRefreshMode.WhenManyTabs && invalid.BackgroundTabRefreshThreshold >= 2,
            "Invalid persisted values must not disable validation.");

        // 常時更新でも、非表示タブの「未開始の初回読み込み」は選択まで待つ。
        var lazy = new CountingModel(Settings("policy-lazy")); Models.Add(lazy);
        lazy.CurrentPath = tabs[0].CurrentPath; lazy.IsHomePage = false;
        var lazyTab = new ExplorerTab { ViewModel = lazy, CurrentPath = lazy.CurrentPath, IsItemsLoaded = false };
        owner.Tabs.Add(lazyTab); owner.SelectedTab = lazyTab; owner.SelectedTab = tabs[0]; Run(Task.Delay(150));
        Assert(lazy.Reads == 0 && !Visible(lazy) && CanRefresh(lazy), "Background policy accidentally enabled an unselected initial load.");
        owner.SelectedTab = lazyTab; Until(() => lazyTab.IsItemsLoaded);
        // Reads は一覧公開より後のタグ読み込みを数える。公開直後にはまだ 0 の場合がある。
        Run((Task)typeof(ExplorerViewModel).GetProperty("PendingInitialTags", Private)!.GetValue(lazy)!);
        Assert(lazy.Reads == 1, "The deferred initial load did not run after selection.");
    }

    private static void CheckSettingsControls(Application app)
    {
        string originalLanguage = LocalizationHelper.CurrentLanguageCode;
        LocalizationHelper.CurrentLanguageCode = "ja-JP";
        try
        {
            foreach (var theme in new[] { "Light", "Dark" })
            {
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                app.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/ControlAnimationStyles.xaml") });
                var service = Settings("controls-" + theme);
                var model = new SettingsViewModel(service);
                var page = new FileListSettingsPage(model);
                page.Background = theme == "Light" ? System.Windows.Media.Brushes.White :
                    new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(32, 32, 32));
                var window = new Window { Content = page, Width = 790, Height = 760, Left = -10000, Top = -10000,
                    ShowActivated = false, ShowInTaskbar = false };
                try
                {
                    window.Show(); Run(Task.Delay(50)); window.UpdateLayout(); page.UpdateLayout();
                    var mode = (ComboBox)page.FindName("BackgroundTabRefreshModeComboBox");
                    var count = (Control)page.FindName("BackgroundTabRefreshThresholdNumberBox");
                    Assert(mode.Items.Count == 3 && Equals(mode.SelectedValue, BackgroundTabRefreshMode.WhenManyTabs) && count.IsEnabled,
                        theme + ": settings controls do not display persisted defaults.");
                    foreach (var item in mode.Items.Cast<ComboBoxItem>())
                        Assert(!item.Content.ToString()!.StartsWith("BackgroundTab"), theme + ": a settings label was not translated.");
                    foreach (var selected in new[] { BackgroundTabRefreshMode.AlwaysUpdate, BackgroundTabRefreshMode.AlwaysPause, BackgroundTabRefreshMode.WhenManyTabs })
                    {
                        mode.SelectedValue = selected;
                        mode.GetBindingExpression(ComboBox.SelectedValueProperty)!.UpdateSource();
                        Run(Task.Delay(10));
                        Assert(service.GetSettings().BackgroundTabRefreshMode == selected && count.IsEnabled == (selected == BackgroundTabRefreshMode.WhenManyTabs),
                            theme + ": selecting a refresh policy did not save it or update threshold input availability.");
                    }
                    var valueProperty = (DependencyProperty)count.GetType().GetField("ValueProperty", BindingFlags.Static | BindingFlags.Public)!.GetValue(null)!;
                    count.SetCurrentValue(valueProperty, 9d);
                    BindingOperations.GetBindingExpression(count, valueProperty)!.UpdateSource();
                    Assert(service.GetSettings().BackgroundTabRefreshThreshold == 9, theme + ": editing the threshold did not save it.");
                    page.UpdateLayout();
                    var preview = Environment.GetEnvironmentVariable("FASTEXPLORER_TAB_REFRESH_PREVIEW_DIR");
                    if (!string.IsNullOrEmpty(preview))
                    {
                        Directory.CreateDirectory(preview);
                        var bitmap = new RenderTargetBitmap(760, 720, 96, 96, System.Windows.Media.PixelFormats.Pbgra32); bitmap.Render(page);
                        var png = new PngBitmapEncoder(); png.Frames.Add(BitmapFrame.Create(bitmap));
                        using var file = File.Create(Path.Combine(preview, "background-tabs-" + theme + ".png")); png.Save(file);
                    }
                }
                finally { window.Close(); }
            }
        }
        finally { LocalizationHelper.CurrentLanguageCode = originalLanguage; }
    }
}
