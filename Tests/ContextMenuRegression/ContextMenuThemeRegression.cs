using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using MenuItem = Wpf.Ui.Controls.MenuItem;

internal static class ContextMenuThemeRegression
{
    const BindingFlags Hidden = BindingFlags.Static | BindingFlags.Instance | BindingFlags.NonPublic;
    static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
    static IEnumerable<DependencyObject> Walk(DependencyObject value)
    {
        yield return value;
        for (int index = 0; index < VisualTreeHelper.GetChildrenCount(value); index++)
            foreach (var child in Walk(VisualTreeHelper.GetChild(value, index))) yield return child;
    }
    internal static void Run(Window owner, ExplorerViewModel vm, WindowSettingsService settings, string file, string theme, Action<bool, string> assert)
    {
        var background = new SolidColorBrush(theme == "Light" ? Color.FromRgb(200, 225, 238) : Color.FromRgb(34, 57, 70));
        var foreground = new SolidColorBrush(theme == "Light" ? Colors.DarkSlateGray : Colors.Ivory);
        var border = new SolidColorBrush(Colors.SlateGray);
        var keys = new[] { "ApplicationBackgroundBrush", "TextFillColorPrimaryBrush", "ControlStrokeColorDefaultBrush" };
        var previous = keys.ToDictionary(key => key, key => owner.Resources.Contains(key) ? owner.Resources[key] : null);
        owner.Resources[keys[0]] = background; owner.Resources[keys[1]] = foreground; owner.Resources[keys[2]] = border;
        var wrapper = typeof(FilesContextMenuWrapper);
        var presentation = wrapper.Assembly.GetType("FastExplorer.Helpers.ContextMenuPresentation")!;
        ContextMenu Root(MenuItem item)
        {
            var menu = new ContextMenu { PlacementTarget = owner };
            presentation.GetMethod("Apply", Hidden)!.Invoke(null, new object[] { menu, owner });
            menu.Items.Add(item); menu.IsOpen = true; Pump(); return menu;
        }
        void CheckPopup(MenuItem item, string operation)
        {
            item.IsSubmenuOpen = true; Pump();
            var popup = item.Template.FindName("Popup", item) as Popup;
            assert(popup?.Child != null, operation + " popup must be visible");
            var surface = Walk(popup!.Child!).OfType<Border>().First();
            assert(ReferenceEquals(surface.Background, background), operation + " must use custom background on its first loading frame");
            assert(ReferenceEquals(surface.BorderBrush, border), operation + " must use custom border on its first loading frame");
        }
        try
        {
            // このメニューはページのXAMLへ依存しない。アプリ全体のリソースや
            // 初期タブ読み込みを起動せず、実際のメニュー作成処理だけを検証する。
            var page = (ExplorerPage)RuntimeHelpers.GetUninitializedObject(typeof(ExplorerPage));
            typeof(ExplorerPage).GetMethod("ShowNetworkContextMenu", Hidden)!.Invoke(page, new object[] { vm, file, owner });
            Pump();
            var network = PresentationSource.CurrentSources.Cast<PresentationSource>()
                .Where(source => source.RootVisual != null).SelectMany(source => Walk(source.RootVisual!)).OfType<ContextMenu>()
                .Single(menu => ReferenceEquals(menu.PlacementTarget, owner));
            assert(ReferenceEquals(network.Background, background) && ReferenceEquals(network.Foreground, foreground), "Network menu must use current custom palette");
            network.IsOpen = false; Pump();

            var sessionType = wrapper.Assembly.GetType("FastExplorer.Services.OpenWithSession")!;
            var worker = sessionType.GetField("Worker", Hidden)!.GetValue(null)!;
            using var release = new ManualResetEventSlim();
            using var entered = new ManualResetEventSlim();
            var block = (Task)worker.GetType().GetMethod("RunAsync", Hidden)!.MakeGenericMethod(typeof(bool)).Invoke(worker,
                new object[] { (Func<bool>)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(10)); return true; }) })!;
            assert(entered.Wait(TimeSpan.FromSeconds(5)), "Open With worker gate must be ready");
            ContextMenu? openMenu = null;
            try
            {
                openMenu = new ContextMenu { PlacementTarget = owner };
                presentation.GetMethod("Apply", Hidden)!.Invoke(null, new object[] { openMenu, owner });
                var item = (MenuItem)wrapper.GetMethod("CreateOpenWithMenuItem", Hidden)!.Invoke(null,
                    new object?[] { new[] { file }, background, border, foreground, owner, null, openMenu })!;
                openMenu.Items.Add(item); openMenu.IsOpen = true; Pump();
                CheckPopup(item, "Open With");
                assert(item.Items.OfType<MenuItem>().Any(child => !child.IsEnabled), "Open With loading state must still be active during colour check");
            }
            finally { if (openMenu != null) openMenu.IsOpen = false; release.Set(); block.GetAwaiter().GetResult(); Pump(); }

            var loader = wrapper.GetProperty("ShellMenuLoader", Hidden)!;
            var original = loader.GetValue(null);
            var pending = new TaskCompletionSource<FilesContextMenu?>(TaskCreationOptions.RunContinuationsAsynchronously);
            ContextMenu? shellMenu = null;
            try
            {
                loader.SetValue(null, (Func<string[], string?, IntPtr, Task<FilesContextMenu?>>)((_, _, _) => pending.Task));
                var shell = new MenuItem { Header = "Shell extensions" };
                shellMenu = Root(shell);
                wrapper.GetMethod("AttachLazyShellMenu", Hidden)!.Invoke(null, new object?[] { shell, shellMenu, new[] { file }, null, owner });
                CheckPopup(shell, "Shell extension");
                assert(!pending.Task.IsCompleted, "Shell loading must remain pending during colour check");
                CheckShellItemIcons(shell, shellMenu, assert);
            }
            finally { if (shellMenu != null) shellMenu.IsOpen = false; pending.TrySetResult(null); loader.SetValue(null, original); Pump(); }
        }
        finally
        {
            foreach (var key in keys) { if (previous[key] == null) owner.Resources.Remove(key); else owner.Resources[key] = previous[key]; }
        }
    }

    private static void CheckShellItemIcons(MenuItem shell, ContextMenu menu, Action<bool, string> assert)
    {
        using var stream = new MemoryStream();
        var pixels = BitmapSource.Create(1, 1, 96, 96, PixelFormats.Bgra32, null, new byte[] { 0, 0, 255, 255 }, 4);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(pixels));
        png.Save(stream);

        var items = new List<Win32ContextMenuItem>
        {
            new() { Label = "Valid icon", Icon = stream.ToArray() },
            new() { Label = "Invalid icon", Icon = [1, 2, 3] },
            new() { Label = "No icon" }
        };
        // The session is only used when opening a nested menu or invoking a command.
        typeof(FilesContextMenuWrapper).GetMethod("PopulateShellItems", Hidden)!.Invoke(null,
            new object?[] { shell, null, items, menu, new List<Task>(), null });
        Pump();

        var item = shell.Items.OfType<MenuItem>().Single(child => Equals(child.Header, "Valid icon"));
        assert(item.Icon is Wpf.Ui.Controls.ImageIcon { Source: BitmapSource { PixelWidth: 1 }, Width: 16, Height: 16 },
            "Shell items must show their supplied bitmap using a 16-DIP image icon");
        assert(Walk(item).OfType<Wpf.Ui.Controls.ImageIcon>().Any(icon => icon.IsVisible && ReferenceEquals(icon, item.Icon)),
            "The submenu template must display the Shell item icon");
        foreach (string label in new[] { "Invalid icon", "No icon" })
            assert(shell.Items.OfType<MenuItem>().Single(child => Equals(child.Header, label)).Icon == null,
                "A missing or undecodable icon must leave the Shell command available");
    }
}
