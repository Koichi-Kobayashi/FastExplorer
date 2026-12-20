using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Pages;
using MenuItem = System.Windows.Controls.MenuItem;

internal static class Program
{
    static int checks, shellLoads;
    static string clipboardText = "";
    static readonly BindingFlags Hidden = BindingFlags.Static | BindingFlags.NonPublic;
    static TaskCompletionSource<FilesContextMenu?> pending = null!;
    static Window owner = null!;
    static ExplorerViewModel vm = null!;
    static void Assert(bool condition, string message) { checks++; if (!condition) throw new InvalidOperationException(message); }
    static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
    static void WaitUntil(Func<bool> ready, string message)
    {
        var watch = Stopwatch.StartNew();
        while (!ready() && watch.Elapsed < TimeSpan.FromSeconds(10)) { Pump(); Thread.Sleep(5); }
        Assert(ready(), message);
    }
    static ContextMenu Selected(string[] paths)
    {
        vm.SelectedItems.Clear();
        foreach (var path in paths) vm.SelectedItems.Add(vm.Items.First(i => i.FullPath == path));
        vm.SelectedItem = vm.SelectedItems.First();
        FilesContextMenuWrapper.ShowContextMenu(paths, owner, 0, 0, placementTarget: owner,
            explorerViewModel: vm, openFolder: _ => { }, openTab: _ => { }, openWindow: _ => { }, rename: () => { });
        Pump();
        return (ContextMenu)typeof(FilesContextMenuWrapper).GetField("_currentContextMenu", Hidden)!.GetValue(null)!;
    }
    static bool Has(ContextMenu menu, string id) => menu.Items.OfType<MenuItem>().Any(i => i.Uid == id && i.Visibility == Visibility.Visible);
    static MenuItem Item(ContextMenu menu, string id) => menu.Items.OfType<MenuItem>().Single(i => i.Uid == id);
    static void Click(MenuItem item)
    {
        item.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, item));
        if (item.Command?.CanExecute(item.CommandParameter) == true) item.Command.Execute(item.CommandParameter);
        Pump();
    }
    [STAThread]
    static void Main(string[] args)
    {
        if (args.Length == 2 && args[0] == "--open-with-probe") { OpenWithProbe.Run(args[1]); return; }
        if (args.Length == 3 && args[0] == "--open-with-invoke") { OpenWithProbe.Invoke(args[1], args[2]); return; }
        BackgroundCreationPathRegression.Run(Assert);
        var root = Path.Combine(Path.GetTempPath(), "FastExplorer-context-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var settingsService = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        typeof(WindowSettingsService).GetField("_settingsFilePath", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(settingsService, Path.Combine(root, "settings.json"));
        typeof(WindowSettingsService).GetField("_settings", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(settingsService, new WindowSettings());
        var loader = typeof(FilesContextMenuWrapper).GetProperty("ShellMenuLoader", Hidden)!;
        var originalLoader = loader.GetValue(null);
        var clipboardWriter = typeof(FilesContextMenuWrapper).GetProperty("CopyPathsToClipboard", Hidden)!;
        var originalClipboardWriter = clipboardWriter.GetValue(null);
        clipboardWriter.SetValue(null, (Action<string>)(text => clipboardText = text));
        loader.SetValue(null, (Func<string[], string?, IntPtr, Task<FilesContextMenu?>>)((_, _, _) =>
        {
            shellLoads++;
            pending = new(TaskCreationOptions.RunContinuationsAsynchronously);
            return pending.Task;
        }));
        try
        {
            var xlsx = Path.Combine(root, "book.xlsx"); File.WriteAllText(xlsx, "fixture");
            var markdown = Path.Combine(root, "foo.md"); File.WriteAllText(markdown, "fixture");
            var folder = Path.Combine(root, "folder"); Directory.CreateDirectory(folder);
            vm = new ExplorerViewModel(new FileSystemService(), windowSettingsService: settingsService);
            vm.Items.Clear();
            foreach (var path in new[] { xlsx, markdown, folder }) vm.Items.Add(new FileSystemItem { FullPath = path, Name = Path.GetFileName(path), IsDirectory = Directory.Exists(path) });
            owner = new Window { Style = new Style(typeof(Window)), Width = 360, Height = 180, Left = 400, Top = 250, Content = new Grid(), ShowInTaskbar = false, WindowStyle = WindowStyle.ToolWindow };
            owner.Show();
            if (args.Contains("--settings-layout-only"))
            {
                SettingsLayoutRegression.Run(settingsService, owner, Assert);
                Console.WriteLine($"PASS: {checks} settings layout assertions.");
                return;
            }
            foreach (var theme in new[] { "Light", "Dark" })
            {
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                app.Resources.MergedDictionaries.Add(new ResourceDictionary
                {
                    Source = new Uri("/FastExplorer;component/Resources/DialogStyles.xaml", UriKind.Relative)
                });
                // App.xaml supplies these surfaces separately from WPF-UI's application backdrop.
                app.Resources["FileDetailsBackgroundBrush"] = theme == "Light" ? Brushes.Snow : Brushes.DimGray;
                app.Resources["TabAndNavigationBackgroundBrush"] = theme == "Light" ? Brushes.WhiteSmoke : Brushes.Black;
                app.Resources["FileDetailsHeaderBackgroundBrush"] = theme == "Light" ? Brushes.GhostWhite : Brushes.DarkSlateGray;
                if (args.Length == 0 || args.Contains("--right-click-selection-only"))
                {
                    RightClickSelectionRegression.Run(owner, vm, settingsService, Assert, () => clipboardText);
                    if (args.Contains("--right-click-selection-only")) continue;
                }
                if (args.Length == 0 || args.Contains("--properties-only"))
                {
                    PropertiesRegression.Run(owner, root, Assert);
                    if (args.Contains("--properties-only")) continue;
                }
                if (args.Contains("--open-with-only"))
                {
                    OpenWithCommandRegression.Run(Assert);
                    OpenWithMenuRegression.Run(owner, root, Assert);
                    continue;
                }
                if (args.Contains("--menu-theme-only"))
                {
                    ContextMenuThemeRegression.Run(owner, vm, settingsService, markdown, theme, Assert);
                    continue;
                }
                if (args.Contains("--favorite-dialog-theme-only"))
                {
                    CheckFavoriteDialogTheme(settingsService, theme);
                    continue;
                }
                if (args.Contains("--tag-row-layout-only"))
                {
                    CheckTagRowLayout(root, theme);
                    continue;
                }
                if (args.Contains("--color-picker-only"))
                {
                    CheckColorPicker(theme);
                    continue;
                }
                if (args.Contains("--tag-presentation-only"))
                {
                    CheckTagPresentation(root, theme);
                    continue;
                }
                var watch = Stopwatch.StartNew();
                var single = Selected([xlsx]); watch.Stop();
                Console.WriteLine($"{theme}: built-in menu including WPF layout {watch.ElapsedMilliseconds} ms; Shell calls = {shellLoads}");
                foreach (var id in new[] { "Open", "Cut", "Copy", "CopyPath", "Rename", "Compress", "Delete", "Properties" }) Assert(Has(single, "BuiltIn." + id), "Missing single file operation " + id);
                Assert(!Has(single, "BuiltIn.OpenTerminal"), "File terminal must be absent");
                Assert(!single.Items.OfType<MenuItem>().Any(i => i.Header?.ToString() == "新規作成"), "Selected items must not contain New");
                Assert(shellLoads == 0, "Opening built-ins must not enumerate Shell");
                Assert(single.Foreground == app.FindResource("TextFillColorPrimaryBrush"), "Theme foreground must match");
                Assert(single.ActualWidth > 0, "WPF menu must be laid out");
                CheckCreateTagMenu(single, theme);
                single.IsOpen = false;

                var dir = Selected([folder]);
                foreach (var id in new[] { "Open", "OpenInNewTab", "OpenInNewWindow", "OpenTerminal", "CopyPath", "Rename" }) Assert(Has(dir, "BuiltIn." + id), "Missing folder operation " + id);
                CheckCreateTagMenu(dir, theme);
                dir.IsOpen = false;
                var multiple = Selected([markdown, xlsx, folder]);
                Assert(!Has(multiple, "BuiltIn.Open") && !Has(multiple, "BuiltIn.OpenWith"), "Mixed selection must not launch applications");
                Assert(!Has(multiple, "BuiltIn.OpenTerminal") && !Has(multiple, "BuiltIn.Rename"), "Multiple selection must not show single-item operations");
                Click(Item(multiple, "BuiltIn.CopyPath"));
                Assert(clipboardText == string.Join(Environment.NewLine, new[] { markdown, xlsx, folder }), "Copy paths must retain all selection paths and order");
                multiple.IsOpen = false;

                var blank = new ListViewEmptyAreaContextMenu(currentPath: root, explorerViewModel: vm) { PlacementTarget = owner };
                blank.IsOpen = true; Pump();
                Assert(blank.Items.OfType<MenuItem>().Any(i => i.Name == "NewMenuItem" && i.Visibility == Visibility.Visible), "Background must preserve New");
                Assert(Has(blank, "BuiltIn.Paste") && Has(blank, "BuiltIn.OpenTerminal"), "Background paste and terminal must remain");
                Assert(!blank.Items.OfType<MenuItem>().Any(i => i.Name == "OpenWithMenuItem" && i.Visibility == Visibility.Visible), "Background must not offer application launch");
                Assert(shellLoads == 0, "Background must not enumerate Shell on open");
                blank.IsOpen = false;
            }
            if (args.Contains("--properties-only"))
            {
                Console.WriteLine($"PASS: {checks} properties selection/owner/STA/error checks.");
                return;
            }
            if (args.Contains("--right-click-selection-only"))
            {
                Console.WriteLine($"PASS: {checks} 右クリック時の選択・メニュー対象の確認。");
                return;
            }
            if (args.Contains("--open-with-only"))
            {
                Console.WriteLine($"PASS: {checks} Open With lifecycle, names, icons, duplicate handlers and theme checks.");
                return;
            }
            if (args.Contains("--menu-theme-only"))
            {
                Console.WriteLine($"PASS: {checks} custom network and initial loading popup theme checks.");
                return;
            }
            if (args.Contains("--favorite-dialog-theme-only"))
            {
                Console.WriteLine($"PASS: {checks} favorite picker dialog theme and cancellation checks.");
                return;
            }
            if (args.Contains("--tag-row-layout-only"))
            {
                Console.WriteLine($"PASS: {checks} tag row selection layout checks.");
                return;
            }
            if (args.Contains("--color-picker-only"))
            {
                Console.WriteLine($"PASS: {checks} color picker theme, input, palette and live resource checks.");
                return;
            }
            if (args.Contains("--tag-presentation-only"))
            {
                Console.WriteLine($"PASS: {checks} tag dialog theme/owner/centering and message box checks.");
                return;
            }
            var registration = Selected([xlsx]);
            if (args.Contains("--settings-escape-only"))
            {
                registration.IsOpen = false;
                CheckSettingsEscape(settingsService);
                Console.WriteLine($"PASS: {checks} tag creation/settings Escape checks.");
                return;
            }
            if (args.Contains("--tag-create-only"))
            {
                registration.IsOpen = false;
                Console.WriteLine($"PASS: {checks} context menu/tag creation checks (file/folder, Light/Dark, owner, centering and Esc cancellation).");
                return;
            }
            Assert(registration.Items.OfType<MenuItem>().All(item => item.ContextMenu == null), "Menu items must not expose right-click favorite registration");
            registration.IsOpen = false;
            var settingsVm = new SettingsViewModel(settingsService);
            ContextCommandPickerRegression.Run(settingsVm, settingsService, owner, Assert);
            Assert(settingsService.GetSettings().ContextMenuFavorites.SequenceEqual(new[] { "BuiltIn.CopyPath" }), "Registration must persist stable ID");
            var favorites = Selected([xlsx]);
            var section = favorites.Items.OfType<MenuItem>().Single(i => Equals(i.Header, "★ よく使う操作"));
            Assert(section.Items.Count == 1, "Registered favorite must appear");
            Assert(((MenuItem)section.Items[0]).Icon != null, "Favorite must retain the built-in icon");
            Click((MenuItem)section.Items[0]);
            Assert(clipboardText == xlsx, "Favorite must execute the same operation");
            Assert(((MenuItem)section.Items[0]).ContextMenu == null, "Favorite must not expose secondary registration menu");
            settingsVm.ReloadContextMenuFavorites();
            settingsVm.SelectedContextMenuFavorite = "BuiltIn.CopyPath";
            settingsVm.RemoveContextMenuFavoriteCommand.Execute(null);
            Assert(settingsService.GetSettings().ContextMenuFavorites.Count == 0, "Favorite removal must persist");
            settingsService.GetSettings().ContextMenuFavorites = ["Legacy.Unknown", "BuiltIn.Rename"];
            var migrationPicker = settingsVm.CreateContextCommandPicker();
            migrationPicker.Candidates.Single(candidate => candidate.Id == "BuiltIn.Paste").IsSelected = true;
            settingsVm.AddContextMenuFavorites(migrationPicker.Candidates);
            settingsVm.AddContextMenuFavorites(migrationPicker.Candidates);
            Assert(settingsService.GetSettings().ContextMenuFavorites.SequenceEqual(new[] { "Legacy.Unknown", "BuiltIn.Rename", "BuiltIn.Paste" }), "Adding twice must preserve old IDs/order without duplicates");
            settingsService.GetSettings().ContextMenuFavorites = ["BuiltIn.Rename", "BuiltIn.CopyPath"];
            var mixedFavorites = Selected([markdown, xlsx]);
            Assert(mixedFavorites.Items.OfType<MenuItem>().Single(i => Equals(i.Header, "★ よく使う操作")).Items.Count == 1, "Unavailable favorites must be hidden");
            mixedFavorites.IsOpen = false;
            settingsVm.ReloadContextMenuFavorites();
            settingsVm.SelectedContextMenuFavorite = "BuiltIn.CopyPath";
            settingsVm.MoveContextMenuFavoriteUpCommand.Execute(null);
            var persisted = JsonSerializer.Deserialize<WindowSettings>(File.ReadAllText(Path.Combine(root, "settings.json")), new JsonSerializerOptions { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
            Assert(persisted.ContextMenuFavorites.SequenceEqual(new[] { "BuiltIn.CopyPath", "BuiltIn.Rename" }), "Favorite order must survive JSON reload");
            settingsService.GetSettings().ContextMenuFavorites = ["BuiltIn.Tag"];
            var taggedMenu = Selected([xlsx]);
            var tagSource = Item(taggedMenu, "BuiltIn.Tag");
            var tagFavorite = (MenuItem)taggedMenu.Items.OfType<MenuItem>().Single(i => Equals(i.Header, "★ よく使う操作")).Items[0];
            Assert(!ReferenceEquals(tagSource, tagFavorite), "Tag favorite must own separate WPF visual children");
            Assert(tagFavorite.HasItems, "Tag favorite must expose the existing lazy tag submenu");
            Assert(tagFavorite.Icon != null, "Tag favorite must preserve the existing tag factory icon");
            taggedMenu.IsOpen = false;
            settingsVm.ShowLegacyContextMenu = false;
            var noLegacy = Selected([xlsx]);
            Assert(!noLegacy.Items.OfType<MenuItem>().Any(i => Equals(i.Header, "従来のWindowsメニューを表示")), "Legacy setting must hide escape hatch");
            noLegacy.IsOpen = false;
            var slow = Selected([xlsx]);
            var shell = slow.Items.OfType<MenuItem>().Single(i => Equals(i.Header, "Shell extensions"));
            shell.IsSubmenuOpen = true; Pump();
            Assert(shellLoads == 1 && !pending.Task.IsCompleted, "Shell must start only at submenu open");
            Assert(slow.IsOpen && Item(slow, "BuiltIn.Copy").IsEnabled, "Built-ins must remain usable while Shell is pending");
            slow.IsOpen = false;
            pending.SetResult(null); Pump();
            var failed = Selected([xlsx]);
            var failedShell = failed.Items.OfType<MenuItem>().Single(i => Equals(i.Header, "Shell extensions"));
            failedShell.IsSubmenuOpen = true; Pump();
            pending.SetException(new InvalidOperationException("Simulated extension failure"));
            for (int i = 0; i < 100 && failedShell.Items[0] is MenuItem status && Equals(status.Header, "読み込み中..."); i++) { Pump(); Thread.Sleep(5); }
            Console.WriteLine($"Failure test: menu open = {failed.IsOpen}, copy present = {Has(failed, "BuiltIn.Copy")}, status = {((MenuItem)failedShell.Items[0]).Header}");
            Assert(failed.IsOpen && Has(failed, "BuiltIn.Copy"), "Extension failure must preserve built-ins");
            failed.IsOpen = false;
            if (args.Contains("--sharing"))
            {
                // Opt-in integration check: read real Windows sharing menus without invoking commands.
                var realLoader = (Func<string[], string?, IntPtr, Task<FilesContextMenu?>>)originalLoader!;
                int backgroundLoads = 0, folderLoads = 0;
                var sessions = new List<FilesContextMenu>();
                loader.SetValue(null, (Func<string[], string?, IntPtr, Task<FilesContextMenu?>>)(async (paths, background, hwnd) =>
                {
                    if (background == null) { folderLoads++; Assert(paths.SequenceEqual(new[] { root }), "Sharing must target current folder"); }
                    else backgroundLoads++;
                    var result = await realLoader(paths, background, hwnd);
                    if (result != null) sessions.Add(result);
                    return result;
                }));
                var blank = new ListViewEmptyAreaContextMenu(currentPath: root, explorerViewModel: vm)
                    { PlacementTarget = owner, StaysOpen = true };
                blank.IsOpen = true; Pump();
                Assert(backgroundLoads == 0 && folderLoads == 0, "Background opening must preserve lazy Shell loading");
                var extensions = blank.Items.OfType<MenuItem>().Single(i => Equals(i.Header, "Shell extensions"));
                extensions.IsSubmenuOpen = true;
                WaitUntil(() => extensions.Items.OfType<MenuItem>().Any(i => i.Header?.ToString()?.Contains("アクセスを許可する") == true), "Windows sharing header must appear");
                Assert(backgroundLoads == 1 && folderLoads == 0, "Folder sharing query must wait for sharing submenu");
                var sharing = extensions.Items.OfType<MenuItem>().Single(i => i.Header?.ToString()?.Contains("アクセスを許可する") == true);
                sharing.IsSubmenuOpen = true;
                WaitUntil(() => sharing.Items.OfType<MenuItem>().Any(i => i.Header?.ToString()?.Contains("特定のユーザー") == true), "Sharing must display specific users");
                Assert(sharing.Items.OfType<MenuItem>().Any(i => Equals(i.Header, "アクセスを削除する")), "Sharing must display remove access");
                Assert(folderLoads == 1, "Empty background sharing submenu must query folder once");
                Console.WriteLine("Sharing: " + string.Join(", ", sharing.Items.OfType<MenuItem>().Select(i => i.Header)));
                sharing.IsSubmenuOpen = false; sharing.IsSubmenuOpen = true; Pump();
                Assert(folderLoads == 1, "Reopening sharing must reuse its session");
                blank.IsOpen = false; Pump();
                var disposed = typeof(FilesContextMenu).GetField("disposedValue", BindingFlags.Instance | BindingFlags.NonPublic)!;
                WaitUntil(() => sessions.All(s => (bool)disposed.GetValue(s)!), "Closing must dispose background and supplemental sessions");
                NativeBackgroundSharingRegression.Run(root, new System.Windows.Interop.WindowInteropHelper(owner).Handle, Assert);
            }
            Console.WriteLine($"PASS: {checks} context menu checks.");
        }
        finally
        {
            loader.SetValue(null, originalLoader);
            clipboardWriter.SetValue(null, originalClipboardWriter);
            owner?.Close();
            if (vm != null) typeof(ExplorerViewModel).GetMethod("CleanupTabResources", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(vm, null);
            if (Path.GetDirectoryName(root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test directory");
            Directory.Delete(root, true);
        }
    }

    private static void CheckCreateTagMenu(ContextMenu menu, string theme)
    {
        var tags = Item(menu, "BuiltIn.Tag");
        tags.IsSubmenuOpen = true;
        WaitUntil(() => tags.Items.OfType<MenuItem>().Any(i => Equals(i.Header, FastExplorer.Helpers.LocalizationHelper.GetString("CreateNewTag"))),
            "Delayed tag menu includes create even with an empty tag list");
        var entries = tags.Items.OfType<MenuItem>().ToArray();
        var create = entries.Single(item => Equals(item.Header, FastExplorer.Helpers.LocalizationHelper.GetString("CreateNewTag")));
        Assert(Equals(entries[^1].Header, FastExplorer.Helpers.LocalizationHelper.GetString("ManageTags")) && ReferenceEquals(entries[^2], create),
            "Create and manage are the final tag menu entries, in that order");
        Exception? failure = null;
        bool inspected = false;
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(50) };
        timer.Tick += (_, _) =>
        {
            var dialog = Application.Current.Windows.OfType<FastExplorer.Views.Windows.TagCreateDialog>().FirstOrDefault();
            if (dialog == null) return;
            timer.Stop();
            try
            {
                Assert(dialog.Owner == owner && dialog.WindowStartupLocation == WindowStartupLocation.CenterOwner, "Context tag creation is owned and centered");
                Assert(dialog.Foreground == Application.Current.FindResource("TextFillColorPrimaryBrush") &&
                    ((Grid)dialog.FindName("RootGrid")).Background == Application.Current.FindResource("FileDetailsBackgroundBrush"), theme + ": tag dialog resolves current theme brushes");
                Assert(Math.Abs((dialog.Left + dialog.ActualWidth / 2) - (owner.Left + owner.ActualWidth / 2)) < 3,
                    "Tag dialog is horizontally centered on its calling window");
                Assert(!menu.IsOpen, "Creation keeps its targets after the context menu closes");
                inspected = true;
                var source = PresentationSource.FromVisual(dialog)!;
                dialog.RaiseEvent(new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Escape)
                    { RoutedEvent = System.Windows.Input.Keyboard.PreviewKeyDownEvent });
                dialog.RaiseEvent(new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Escape)
                    { RoutedEvent = System.Windows.Input.Keyboard.KeyDownEvent });
            }
            catch (Exception ex) { failure = ex; dialog.Close(); }
        };
        timer.Start();
        try { Click(create); }
        finally { timer.Stop(); }
        if (failure != null) throw failure;
        Assert(inspected && owner.IsVisible, "Esc cancels tag creation and leaves the caller open");
    }

    private static void CheckFavoriteDialogTheme(WindowSettingsService service, string theme)
    {
        service.GetSettings().ContextMenuFavorites = new() { "BuiltIn.CopyPath" };
        foreach (var variant in new[] { "standard", "custom" })
        {
            var custom = new ResourceDictionary();
            if (variant == "custom")
            {
                custom["ApplicationBackgroundBrush"] = new SolidColorBrush(theme == "Light" ? Color.FromRgb(204, 234, 239) : Color.FromRgb(20, 46, 52));
                custom["ControlFillColorDefaultBrush"] = new SolidColorBrush(theme == "Light" ? Color.FromRgb(225, 244, 247) : Color.FromRgb(30, 62, 68));
                custom["ControlFillColorSecondaryBrush"] = new SolidColorBrush(theme == "Light" ? Color.FromRgb(210, 232, 238) : Color.FromRgb(40, 74, 80));
                custom["ControlStrokeColorDefaultBrush"] = new SolidColorBrush(theme == "Light" ? Color.FromRgb(170, 200, 210) : Color.FromRgb(70, 100, 110));
                Application.Current.Resources.MergedDictionaries.Add(custom);
            }
            var settings = new SettingsViewModel(service);
            var originalFavorites = service.GetSettings().ContextMenuFavorites.ToArray();
            var window = new FastExplorer.Views.Windows.SettingsWindow(settings) { Owner = owner, ShowInTaskbar = false };
            var host = (Wpf.Ui.Controls.ContentDialogHost)window.FindName("RootContentDialog");
            try
            {
                window.Show();
                var frame = (Frame)window.FindName("SettingsContentFrame");
                ((System.Windows.Controls.Primitives.ButtonBase)window.FindName("ContextMenuNavItem")).RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
                WaitUntil(() => frame.Content is FastExplorer.Views.Pages.SettingsPage.ContextMenuSettingsPage { IsLoaded: true }, "Context menu settings page loads");
                var page = (FastExplorer.Views.Pages.SettingsPage.ContextMenuSettingsPage)frame.Content;
                var button = (Button)page.FindName("AddContextMenuFavoriteButton");
                button.BringIntoView(); window.UpdateLayout();
                button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                WaitUntil(() => host.Content is Wpf.Ui.Controls.ContentDialog { IsLoaded: true }, "Favorite picker opens");
                var dialog = (Wpf.Ui.Controls.ContentDialog)host.Content;
                window.UpdateLayout(); Pump();
                Assert(dialog.Background == Application.Current.FindResource("ControlFillColorDefaultBrush"), theme + " " + variant + " footer background");
                Assert(dialog.Foreground == Application.Current.FindResource("TextFillColorPrimaryBrush"), "Dialog foreground");
                Assert(dialog.BorderBrush == Application.Current.FindResource("ControlStrokeColorDefaultBrush"), "Dialog border");
                var borders = VisualDescendants(dialog).OfType<Border>().ToArray();
                Assert(borders.Any(border => border.Background == Application.Current.FindResource("ApplicationBackgroundBrush")), "Body overlay uses the application theme");
                Assert(borders.Any(border => border.BorderThickness == new Thickness(0, 1, 0, 0)
                    && border.BorderBrush == Application.Current.FindResource("ControlStrokeColorDefaultBrush")), "Footer separator uses the theme");
                var close = (Wpf.Ui.Controls.Button)dialog.Template.FindName("CloseButton", dialog);
                Assert(close.Background == Application.Current.FindResource("ControlFillColorDefaultBrush"), "Cancel background");
                Assert(close.Foreground == Application.Current.FindResource("TextFillColorPrimaryBrush"), "Cancel foreground");
                Assert(close.BorderBrush == Application.Current.FindResource("ControlStrokeColorDefaultBrush"), "Cancel border");
                var picker = (FastExplorer.Views.Pages.SettingsPage.ContextCommandPicker)dialog.Content;
                var boxes = VisualDescendants(picker).OfType<CheckBox>().ToArray();
                Assert(boxes.Length > 0, "Picker renders candidates");
                foreach (var box in boxes)
                {
                    Assert(((TextBlock)box.Content).Foreground == box.Foreground, "Candidate label follows checkbox foreground, including disabled state");
                    if (!box.IsEnabled)
                    {
                        Assert(box.IsChecked == true, "Registered command stays checked and disabled");
                        continue;
                    }
                    Assert(box.Background == Application.Current.FindResource("ControlFillColorDefaultBrush"), "Unchecked background");
                    Assert(box.Foreground == Application.Current.FindResource("TextFillColorPrimaryBrush"), "Checkbox foreground");
                    Assert(box.BorderBrush == Application.Current.FindResource("ControlStrokeColorDefaultBrush"), "Checkbox border");
                    Assert(((TextBlock)box.Content).Foreground == Application.Current.FindResource("TextFillColorPrimaryBrush"), "Candidate label foreground");
                }
                Assert(!dialog.IsPrimaryButtonEnabled, "Add stays disabled until a new item is selected");
                boxes.First(box => box.IsEnabled).IsChecked = true; Pump();
                Thread.Sleep(300); Pump();
                Assert(dialog.IsPrimaryButtonEnabled, "Selecting a command enables Add");
                Assert(!button.IsEnabled, "Parent action remains disabled while picker is open");
                var bitmap = new System.Windows.Media.Imaging.RenderTargetBitmap((int)Math.Ceiling(dialog.ActualWidth),
                    (int)Math.Ceiling(dialog.ActualHeight), 96, 96, PixelFormats.Pbgra32);
                bitmap.Render(dialog);
                var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
                encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
                using (var stream = File.Create(Path.Combine(Directory.GetCurrentDirectory(), ".test-results", $"favorite-dialog-{theme}-{variant}.png"))) encoder.Save(stream);
                var source = PresentationSource.FromVisual(window)!;
                window.RaiseEvent(new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Escape)
                    { RoutedEvent = System.Windows.Input.Keyboard.PreviewKeyDownEvent });
                window.RaiseEvent(new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Escape)
                    { RoutedEvent = System.Windows.Input.Keyboard.KeyDownEvent });
                WaitUntil(() => host.Content == null && button.IsEnabled, "Cancel restores parent action");
                Assert(window.IsVisible, "Escape cancels only the child dialog and keeps Settings open");
                Assert(service.GetSettings().ContextMenuFavorites.SequenceEqual(originalFavorites), "Cancel does not save the selected command");
            }
            finally
            {
                if (host.Content is Wpf.Ui.Controls.ContentDialog dialog) dialog.Hide();
                window.Close();
                Application.Current.Resources.MergedDictionaries.Remove(custom);
            }
        }
    }

    private static void CheckTagRowLayout(string root, string theme)
    {
        var page = new FastExplorer.Views.Pages.SettingsPage.TagsSettingsPage();
        var database = (TagDatabaseService)Activator.CreateInstance(typeof(TagDatabaseService),
            BindingFlags.Instance | BindingFlags.NonPublic, null,
            new object[] { Path.Combine(root, "layout-tags.db"), 1 }, null)!;
        typeof(TagsSettingsViewModel).GetField("_database", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(page.ViewModel, database);
        var host = new Window { Style = new Style(typeof(Window)), Width = 550, Height = 560, Content = page, ShowInTaskbar = false };
        host.Show(); Pump();
        var loading = page.ViewModel.LoadTagsAsync();
        WaitUntil(() => loading.IsCompleted, "Isolated tag loading completes");
        page.ViewModel.Tags = new(new[]
        {
            new TagItemViewModel { Key = "system", DisplayName = "Home", Color = "#3B82F6", SortOrder = 1, IsSystem = true },
            new TagItemViewModel { Key = "one", DisplayName = "MVVM", Color = "#3B82F6", SortOrder = 100 },
            new TagItemViewModel { Key = "two", DisplayName = "Hobby", Color = "#8B5CF6", SortOrder = 101 }
        });
        Pump();
        var grid = (DataGrid)page.FindName("TagsDataGrid");
        try
        {
            grid.UnselectAll(); Pump();
            var rows = Enumerable.Range(0, 3).Select(index => (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(index)).ToArray();
            Assert(rows.All(row => row != null), "All fixture rows are realized");
            var cells = rows.SelectMany(row => VisualDescendants(row).OfType<DataGridCell>()).ToArray();
            Assert(cells.Length == 15, "All five columns in three rows are measured");
            var buttons = rows.SelectMany(row => VisualDescendants(row).OfType<Button>()).ToArray();
            Assert(buttons.Length == 6, "Edit/delete buttons in all three rows are measured");
            var elements = cells.Select(cell => (FrameworkElement)cell.Content).Concat(buttons).ToArray();
            Rect Bounds(FrameworkElement element) => new(element.TranslatePoint(new Point(), grid), element.RenderSize);
            var original = elements.Select(Bounds).ToArray();
            var columns = grid.Columns.Select(column => column.ActualWidth).ToArray();
            foreach (var index in new[] { 0, 1, 2, 1 })
            {
                grid.SelectedIndex = index;
                grid.Focus(); Pump();
                var marker = (FrameworkElement)rows[index].Template.FindName("ActiveRectangle", rows[index]);
                Assert(marker.IsVisible, "Selected row marker stays visible");
                for (var i = 0; i < elements.Length; i++)
                {
                    var actual = Bounds(elements[i]);
                    Assert(Math.Abs(actual.X - original[i].X) < 0.1 && Math.Abs(actual.Y - original[i].Y) < 0.1
                        && Math.Abs(actual.Width - original[i].Width) < 0.1 && Math.Abs(actual.Height - original[i].Height) < 0.1,
                        $"{theme}: selection shifted cell content {i}: {original[i]} -> {actual}");
                }
                Assert(grid.Columns.Select(column => column.ActualWidth).SequenceEqual(columns), "Selection preserves column widths");
                owner.Activate(); Pump();
                for (var i = 0; i < elements.Length; i++) Assert(Bounds(elements[i]) == original[i], "Unfocused selection preserves position");
            }
            var bitmap = new System.Windows.Media.Imaging.RenderTargetBitmap((int)Math.Ceiling(page.ActualWidth),
                (int)Math.Ceiling(page.ActualHeight), 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(page);
            var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
            encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
            using (var stream = File.Create(Path.Combine(Directory.GetCurrentDirectory(), ".test-results", "tag-row-layout-" + theme + ".png"))) encoder.Save(stream);
            grid.UnselectAll(); Pump();
            for (var i = 0; i < elements.Length; i++) Assert(Bounds(elements[i]) == original[i], "Clearing selection preserves position");
        }
        finally { host.Close(); }
    }

    private static IEnumerable<DependencyObject> VisualDescendants(DependencyObject root)
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            yield return child;
            foreach (var descendant in VisualDescendants(child)) yield return descendant;
        }
    }

    private static void CheckColorPicker(string theme)
    {
        owner.Activate(); Pump();
        var initial = Color.FromArgb(255, 59, 130, 246);
        var dialog = new FastExplorer.Views.Windows.ColorPickerDialog(initial);
        Exception? failure = null;
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
        timer.Tick += (_, _) =>
        {
            timer.Stop();
            try
            {
                Assert(dialog.Owner == owner, "Color picker owner");
                Assert(dialog.Foreground == Application.Current.FindResource("TextFillColorPrimaryBrush"), theme + " dialog foreground");
                var grid = (Grid)dialog.FindName("RootGrid");
                Assert(grid.Background == Application.Current.FindResource("FileDetailsBackgroundBrush"), theme + " dialog background");
                var picker = (Control)dialog.FindName("ColorPicker");
                var inputs = VisualDescendants(picker).OfType<TextBox>().ToArray();
                Assert(inputs.Length == 5, "RGB and both hex fields must exist");
                foreach (var input in inputs)
                {
                    Assert(input.Foreground == picker.Foreground, theme + " input foreground");
                    Assert(input.Background == Application.Current.FindResource("ControlFillColorDefaultBrush"), theme + " input background");
                    Assert(input.BorderBrush == picker.BorderBrush, theme + " input border");
                }
                var labels = VisualDescendants(picker).OfType<TextBlock>().Where(t => new[] { "Hue", "R", "G", "B", "A" }.Contains(t.Text)).ToArray();
                Assert(labels.Length == 5, "All color channel labels must exist");
                foreach (var label in labels)
                    Assert(label.Foreground == picker.Foreground, theme + " label foreground");
                Assert(dialog.SelectedColor == initial, "Applying theme must preserve the selected color");
                var palette = (ItemsControl)picker.Template.FindName("PART_PaletteItems", picker);
                Assert(palette.Items.Count == 32, "All palette colors remain available");

                var output = Path.Combine(Directory.GetCurrentDirectory(), ".test-results", "color-picker-" + theme + ".png");
                var bitmap = new System.Windows.Media.Imaging.RenderTargetBitmap((int)Math.Ceiling(grid.ActualWidth),
                    (int)Math.Ceiling(grid.ActualHeight), 96, 96, PixelFormats.Pbgra32);
                bitmap.Render(grid);
                var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
                encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
                using (var stream = File.Create(output)) encoder.Save(stream);

                var red = inputs.First(input => !input.IsReadOnly);
                red.Text = "120";
                red.GetBindingExpression(TextBox.TextProperty)!.UpdateSource();
                Pump();
                Assert(dialog.SelectedColor == Color.FromArgb(255, 120, 130, 246), "RGB editing must update the selected color");
                var custom = new ResourceDictionary
                {
                    ["ControlFillColorDefaultBrush"] = new SolidColorBrush(Color.FromRgb(30, 65, 65)),
                    ["ControlStrokeColorDefaultBrush"] = new SolidColorBrush(Color.FromRgb(80, 130, 130)),
                    ["TextFillColorPrimaryBrush"] = new SolidColorBrush(Color.FromRgb(210, 245, 240))
                };
                Application.Current.Resources.MergedDictionaries.Add(custom);
                // Theme application shares the dictionaries already present; the
                // application theme service updates brush resources in place.
                dialog.Resources.MergedDictionaries.Add(custom);
                Pump();
                foreach (var input in inputs)
                {
                    Assert(input.Background == custom["ControlFillColorDefaultBrush"], "Custom input background updates live");
                    Assert(input.Foreground == custom["TextFillColorPrimaryBrush"], "Custom input foreground updates live");
                    Assert(input.BorderBrush == custom["ControlStrokeColorDefaultBrush"], "Custom border updates live");
                }
                Assert(dialog.SelectedColor == Color.FromArgb(255, 120, 130, 246), "Theme update must preserve RGB edits");
                Assert(palette.Items.Count == 32, "Theme update must preserve palette");
                var swatch = VisualDescendants(palette).OfType<Button>().First(button => button.Name == "PART_PaletteSwatchButton");
                swatch.RaiseEvent(new RoutedEventArgs(Button.ClickEvent, swatch));
                Pump();
                Assert(dialog.SelectedColor == Color.FromArgb(255, 245, 158, 11), "Palette selection must still update the selected color");
            }
            catch (Exception ex) { failure = ex; }
            finally { dialog.Close(); }
        };
        timer.Start();
        dialog.ShowDialog();
        timer.Stop();
        if (failure != null) throw failure;
    }

    private static void CheckTagPresentation(string root, string theme)
    {
        var database = (TagDatabaseService)Activator.CreateInstance(typeof(TagDatabaseService),
            BindingFlags.Instance | BindingFlags.NonPublic, null,
            new object[] { Path.Combine(root, "missing-tags.db"), 1 }, null)!;
        foreach (var kind in new[] { "list", "key" })
        {
            owner.Activate(); Pump();
            Window dialog = kind == "list"
                ? new FastExplorer.Views.Windows.TaggedFilesListDialog(database: database)
                : new FastExplorer.Views.Windows.TagKeyEditDialog("fixture", "Fixture", "#3B82F6", 100);
            Assert(dialog.Owner == owner, theme + " " + kind + " owner");
            Assert(dialog.WindowStartupLocation == WindowStartupLocation.CenterOwner, kind + " startup location");
            var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(150) };
            Exception? failure = null;
            timer.Tick += (_, _) =>
            {
                timer.Stop();
                try
                {
                    Assert(dialog.Foreground == Application.Current.FindResource("TextFillColorPrimaryBrush"), theme + " foreground");
                    var grid = (Grid)dialog.FindName("RootGrid");
                    Assert(grid.Background == Application.Current.FindResource("FileDetailsBackgroundBrush"), theme + " background");
                    Assert(Math.Abs(dialog.Left + dialog.ActualWidth / 2 - owner.Left - owner.ActualWidth / 2) < 3, kind + " horizontal center");
                    Assert(Math.Abs(dialog.Top + dialog.ActualHeight / 2 - owner.Top - owner.ActualHeight / 2) < 3, kind + " vertical center");

                    // Open the real delete confirmation from a nested window positioned
                    // away from its owner. Cancel it without modifying the database.
                    dialog.Left = owner.Left + 80;
                    var vm = new TagsSettingsViewModel(database);
                    var messageTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(150) };
                    messageTimer.Tick += (_, _) =>
                    {
                        var box = Application.Current.Windows.OfType<Wpf.Ui.Controls.MessageBox>().FirstOrDefault();
                        if (box == null) return;
                        messageTimer.Stop();
                        try
                        {
                            Assert(box.Owner == owner, "Message owner must be the application window");
                            Assert(box.WindowStartupLocation == WindowStartupLocation.CenterOwner, "WPF-UI CenterOwner option");
                            Assert(Math.Abs(box.Left + box.ActualWidth / 2 - owner.Left - owner.ActualWidth / 2) < 3, "Message horizontal center after content sizing");
                            Assert(Math.Abs(box.Top + box.ActualHeight / 2 - owner.Top - owner.ActualHeight / 2) < 3, "Message vertical center after content sizing");
                        }
                        catch (Exception ex) { failure = ex; }
                        finally { box.TemplateButtonCommand.Execute(Wpf.Ui.Controls.MessageBoxButton.Close); }
                    };
                    messageTimer.Start();
                    var deletion = vm.DeleteTagCommand.ExecuteAsync(new TagItemViewModel { Key = "fixture", DisplayName = "Fixture" });
                    WaitUntil(() => deletion.IsCompleted, "Canceled deletion completes");
                    messageTimer.Stop();
                    deletion.GetAwaiter().GetResult();
                    Assert(!File.Exists(Path.Combine(root, "missing-tags.db")), "Cancel must not create or write a database");
                }
                catch (Exception ex) { failure = ex; }
                finally { dialog.Close(); }
            };
            timer.Start();
            dialog.ShowDialog();
            timer.Stop();
            if (failure != null) throw failure;
        }
    }

    private static void CheckSettingsEscape(WindowSettingsService service)
    {
        var settings = new SettingsViewModel(service);
        var window = new FastExplorer.Views.Windows.SettingsWindow(settings) { Owner = owner };
        try
        {
            window.Show();
            var frame = (Frame)window.FindName("SettingsContentFrame");
            ((System.Windows.Controls.Primitives.ButtonBase)window.FindName("ContextMenuNavItem")).RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
            WaitUntil(() => frame.Content is FastExplorer.Views.Pages.SettingsPage.ContextMenuSettingsPage { IsLoaded: true }, "Settings page loads");
            var page = (FastExplorer.Views.Pages.SettingsPage.ContextMenuSettingsPage)frame.Content;
            var source = PresentationSource.FromVisual(window)!;
            void Escape()
            {
                window.RaiseEvent(new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Escape)
                    { RoutedEvent = System.Windows.Input.Keyboard.PreviewKeyDownEvent });
                window.RaiseEvent(new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Escape)
                    { RoutedEvent = System.Windows.Input.Keyboard.KeyDownEvent });
            }
            var button = (System.Windows.Controls.Button)page.FindName("AddContextMenuFavoriteButton");
            button.BringIntoView(); window.UpdateLayout();
            button.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            var host = (Wpf.Ui.Controls.ContentDialogHost)window.FindName("RootContentDialog");
            WaitUntil(() => host.Content is Wpf.Ui.Controls.ContentDialog, "Child picker opens");
            Escape();
            WaitUntil(() => host.Content == null, "Escape cancels the child ContentDialog");
            Assert(window.IsVisible, "Child cancellation leaves Settings open");
            settings.ShowHorizontalGridLines = true;
            Escape();
            Assert(!window.IsVisible && service.GetSettings().ShowHorizontalGridLines, "Escape closes Settings through existing close/save behavior");
            var reopened = new FastExplorer.Views.Windows.SettingsWindow(settings) { Owner = owner };
            reopened.Show(); Assert(reopened.IsVisible, "Settings can reopen after Escape"); reopened.Close();
        }
        finally { window.Close(); }
    }
}
