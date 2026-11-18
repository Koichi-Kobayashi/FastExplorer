using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Pages;
using static FastExplorer.ShellContextMenu.FilesContextMenuWrapper;

internal static class Program
{
    private static int checks;
    private static void Check(bool ok, string message) { checks++; if (!ok) throw new Exception(message); }
    private static string Zip(string root, string name, params string[] entries)
    {
        var path = Path.Combine(root, name + ".zip");
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        foreach (var entry in entries)
        {
            var item = zip.CreateEntry(entry);
            if (!entry.EndsWith('/')) { using var writer = new StreamWriter(item.Open()); writer.Write("new content"); }
        }
        return path;
    }
    [STAThread]
    private static void Main()
    {
        var root = Path.Combine(Path.GetTempPath(), "FastExplorer-extraction-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        try
        {
            var multi = Zip(root, "Sample", "a.txt", "b.txt");
            var single = Zip(root, "Single", "nested/", "nested/a.txt", "nested/b.txt");
            var oneFile = Zip(root, "One", "only.txt");
            var empty = Zip(root, "Empty");
            Check(CanExtractArchives([multi, single]), "Multiple archives supported");
            Check(!CanExtractArchives([multi, root]), "Mixed file/folder selection excluded");
            Check(!NeedsSmartExtractionFolder([]), "Empty archive has no wrapper");
            Check(NeedsSmartExtractionFolder(["a/", "a/x", "b\\x"]), "Distinct top level components");
            Check(!NeedsSmartExtractionFolder(["a/", "a/x", "a\\y"]), "Single top directory");
            (bool Success, string[] CreatedFolders) Extract(string path, ExtractionMode mode, string? target = null,
                bool existing = false, Func<string[], bool>? confirm = null, CancellationToken token = default,
                Action<long, long>? report = null) => ExtractArchiveForMode(path, mode, target ?? root, existing,
                    null, confirm ?? (_ => true), token, report);
            var first = Extract(multi, ExtractionMode.ChildFolder);
            Check(first.Success && first.CreatedFolders.SequenceEqual([Path.Combine(root, "Sample")]), "Named folder created");
            File.WriteAllText(Path.Combine(root, "Sample (2)"), "preserve");
            var second = Extract(multi, ExtractionMode.ChildFolder);
            Check(second.CreatedFolders.Single() == Path.Combine(root, "Sample (3)"), "Folder and file collisions get unique name");
            Check(File.ReadAllText(Path.Combine(root, "Sample (2)")) == "preserve", "Collision file preserved");
            Check(Extract(multi, ExtractionMode.Smart).CreatedFolders.Single().EndsWith("Sample (4)"), "Smart multi creates wrapper");
            var direct = Extract(single, ExtractionMode.Smart);
            Check(direct.Success && direct.CreatedFolders.SequenceEqual([Path.Combine(root, "nested")]), "Smart single directory extracts directly and reveals new directory");
            Check(Extract(single, ExtractionMode.Smart).CreatedFolders.Length == 0, "Existing directory not reported as new");
            Check(Extract(oneFile, ExtractionMode.Smart).CreatedFolders.Length == 0 && File.Exists(Path.Combine(root, "only.txt")), "Single file smart extracts directly");
            Check(Extract(empty, ExtractionMode.Smart).CreatedFolders.Length == 0, "Empty smart archive creates no wrapper");
            Check(Extract(multi, ExtractionMode.Here).CreatedFolders.Length == 0, "Here extracts files without selecting nonexistent folder");
            File.WriteAllText(Path.Combine(root, "a.txt"), "old");
            Check(!Extract(multi, ExtractionMode.Here, confirm: _ => false).Success, "Overwrite refusal cancels");
            Check(File.ReadAllText(Path.Combine(root, "a.txt")) == "old", "Refused overwrite preserves data");
            Check(Extract(multi, ExtractionMode.Here).Success && File.ReadAllText(Path.Combine(root, "a.txt")) == "new content", "Approved overwrite succeeds");
            var chosen = Path.Combine(root, "chosen");
            Check(Extract(multi, ExtractionMode.ChooseDestination, chosen).CreatedFolders.Single() == chosen, "Custom destination created");
            Check(Extract(multi, ExtractionMode.ChooseDestination, chosen, true).CreatedFolders.Length == 0, "Browse-selected existing folder reused");
            Check(Extract(multi, ExtractionMode.ChooseDestination, chosen).CreatedFolders.Single() == chosen + " (2)", "Typed destination uses Files unique-name policy");
            using var cancel = new CancellationTokenSource();
            bool cancelled = false;
            try { Extract(multi, ExtractionMode.ChildFolder, report: (_, _) => cancel.Cancel(), token: cancel.Token); }
            catch (OperationCanceledException) { cancelled = true; }
            Check(cancelled, "Cancellation during extraction honored");
            Check(!Directory.Exists(Path.Combine(root, "Sample (5)")), "Cancelled staging and new empty root removed");
            Check(!Directory.EnumerateDirectories(root, ".fastexplorer-extract-*", SearchOption.AllDirectories).Any(), "No staging directories left");
            var unsafeZip = Zip(root, "Unsafe", "../escape.txt");
            bool rejected = false;
            try { Extract(unsafeZip, ExtractionMode.ChildFolder); } catch (InvalidDataException) { rejected = true; }
            Check(rejected && !File.Exists(Path.Combine(root, "escape.txt")), "Unsafe archive rejected");
            Check(Extract(multi, ExtractionMode.ChildFolder).Success, "Extraction still works after cancellation and failure");
            // Windows libarchive ZipCrypto fixture; local CRC/sizes populated from the central directory for seekable ZIP compatibility.
            var encrypted = Path.Combine(root, "Encrypted.zip");
            File.WriteAllBytes(encrypted, Convert.FromBase64String("UEsDBBQACQAIAIgNcl2a4jqjHgAAABAAAAAKACAAc2VjcmV0LnR4dHV4CwABBAAAAAAEAAAAAFVUDQAHYYT8amGE/GphhPxqQBr2QdsGfSjvxaKecNaGHOvQDjTRiGPBnRZsWSvTUEsHCJriOqMeAAAAEAAAAFBLAQIUAxQACQAIAIgNcl2a4jqjHgAAABAAAAAKABgAAAAAAAAAAAC2gQAAAABzZWNyZXQudHh0dXgLAAEEAAAAAAQAAAAAVVQFAAFhhPxqUEsFBgAAAAABAAEAUAAAAHYAAAAAAA=="));
            var protectedResult = ExtractArchiveForMode(encrypted, ExtractionMode.ChildFolder, root, false,
                "test-password", _ => true, default, null);
            Check(protectedResult.Success && File.ReadAllText(Path.Combine(protectedResult.CreatedFolders.Single(), "secret.txt")) == "password content", "Password-protected ZIP extracts with existing engine");
            bool wrongPassword = false;
            try { ExtractArchiveForMode(encrypted, ExtractionMode.ChildFolder, root, false, "wrong", _ => true, default, null); }
            catch (Exception) { wrongPassword = true; }
            Check(wrongPassword && !Directory.Exists(Path.Combine(root, "Encrypted (2)")), "Wrong password fails without publishing data");
            CheckMenuAndSelection(root, multi);
            Console.WriteLine($"PASS: {checks} archive extraction assertions");
        }
        finally { Directory.Delete(root, recursive: true); }
    }

    private static void CheckMenuAndSelection(string root, string zip)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var owner = new Window { Style = new Style(typeof(Window)), Width = 400, Height = 230, ShowInTaskbar = false };
        var settings = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), BindingFlags.Instance | BindingFlags.NonPublic,
            null, [Path.Combine(root, "settings.json"), null], null)!;
        var model = new ExplorerViewModel(new FileSystemService(), windowSettingsService: settings);
        var menu = new ContextMenu();
        var factory = typeof(FilesContextMenuWrapper).GetMethod("CreateExtractionMenu", BindingFlags.NonPublic | BindingFlags.Static)!;
        var parent = (System.Windows.Controls.MenuItem)factory.Invoke(null,
            [new[] { zip }, owner, model, Brushes.White, Brushes.Gray, Brushes.Black, null!, menu])!;
        Check(parent.Items.Count == 4 && parent.Command == null, "Extraction parent owns four child commands");
        var children = parent.Items.Cast<System.Windows.Controls.MenuItem>().ToArray();
        Check(children[0].InputGestureText == "Ctrl+E" && children[1].InputGestureText == "Ctrl+Shift+E", "Shortcut hints preserved");
        var multiple = (System.Windows.Controls.MenuItem)factory.Invoke(null,
            [new[] { zip, zip }, owner, model, Brushes.White, Brushes.Gray, Brushes.Black, null!, menu])!;
        Check(!((System.Windows.Controls.MenuItem)multiple.Items[0]).IsEnabled &&
            multiple.Items.Cast<System.Windows.Controls.MenuItem>().Skip(1).All(i => i.IsEnabled), "Only destination dialog disabled for multiple selection");
        menu.Items.Add(parent);
        var tab = new ExplorerTab { ViewModel = model };
        var grid = new DataGrid { DataContext = tab, AutoGenerateColumns = false, IsReadOnly = true };
        grid.Columns.Add(new DataGridTextColumn { Binding = new System.Windows.Data.Binding("Name") });
        for (int i = 0; i < 120; i++) model.Items.Add(new FileSystemItem { Name = "folder" + i, FullPath = Path.Combine(root, "folder" + i), IsDirectory = true });
        grid.ItemsSource = model.Items;
        owner.Content = grid;
        owner.Show();
        owner.Activate();
        Pump();
        menu.PlacementTarget = grid;
        menu.IsOpen = true;
        parent.IsSubmenuOpen = true;
        Pump();
        Check(parent.IsSubmenuOpen, "Submenu opens");
        parent.IsSubmenuOpen = false;
        menu.IsOpen = false;
        Pump();
        Check(!parent.IsSubmenuOpen, "Submenu closes");
        var last = model.Items.Last();
        FileListDialogFocus.RevealFolders(owner, model, [last.FullPath]);
        Pump();
        Check(ReferenceEquals(grid.SelectedItem, last) && ReferenceEquals(model.SelectedItem, last), "New folder selected in grid and model");
        Check(grid.ItemContainerGenerator.ContainerFromItem(last) is DataGridRow { IsVisible: true }, "Offscreen folder scrolled into view");
        Check(grid.IsKeyboardFocusWithin, "Revealed folder has keyboard focus");
        FileListDialogFocus.RevealFolders(owner, model, [model.Items[3].FullPath]);
        Pump();
        Check(ReferenceEquals(grid.SelectedItem, model.Items[3]), "Successive extraction replaces selection");
        FolderSortStateBehavior.SetEnabled(grid, true);
        CheckDownloadsRefreshSort(model);
        Wait(model.TryNavigateToPathAsync(root));
        model.SortByColumn("Name");
        model.SortByColumn("Ascending");
        Wait(model.PendingSort);
        int notifications = 0;
        var monitor = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(30) };
        monitor.Tick += (_, _) =>
        {
            foreach (var message in app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().ToArray())
            {
                notifications++;
                ((Window)message).Close();
            }
        };
        monitor.Start();
        var integration = Zip(root, "Integration", "one.txt", "two.txt");
        Wait(RunExtractionAsync([integration], ExtractionMode.ChildFolder, owner, model));
        Until(() => (grid.SelectedItem as FileSystemItem)?.FullPath == Path.Combine(root, "Integration"));
        Check(notifications == 0, "Successful UI extraction shows no completion message");
        Check(model.Items.Any(i => i.FullPath == Path.Combine(root, "Integration")), "Asynchronous operation publication adds new folder");
        Wait(model.Refresh(false));
        Pump();
        Check((grid.SelectedItem as FileSystemItem)?.FullPath == Path.Combine(root, "Integration"), "Selection survives subsequent watcher-style refresh");
        Check(model.SortColumn == "Name" && model.SortAscending, "Extraction and refresh retain name sort");
        Wait(RunExtractionAsync([integration], ExtractionMode.ChildFolder, owner, model));
        Until(() => (grid.SelectedItem as FileSystemItem)?.FullPath == Path.Combine(root, "Integration (2)"));
        Check(notifications == 0, "Successive UI extraction remains silent");
        Wait(RunExtractionAsync([Path.Combine(root, "Unsafe.zip")], ExtractionMode.ChildFolder, owner, model));
        Check(notifications == 1, "Failed extraction retains error notification");
        var view = new ListView { DataContext = tab, ItemsSource = model.Items, DisplayMemberPath = "Name" };
        owner.Content = view;
        Pump();
        var destination = model.Items.First(i => i.Name == "Integration (2)");
        FileListDialogFocus.RevealFolders(owner, model, [destination.FullPath]);
        Pump();
        Check(ReferenceEquals(view.SelectedItem, destination) && view.IsKeyboardFocusWithin, "List view selection and Enter-ready focus");
        CheckShortcuts(root, owner, model, settings, tab, view, () => notifications);
        monitor.Stop();
        model.CleanupTabResources();
        owner.Close();
        app.Shutdown();
    }

    private static void CheckDownloadsRefreshSort(ExplorerViewModel model)
    {
        var downloads = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
        if (!Directory.Exists(downloads))
        {
            Console.WriteLine("SKIP: no local Downloads folder for refresh sort assertions");
            return;
        }

        Wait(model.TryNavigateToPathAsync(downloads));
        Check(model.SortColumn == "LastModified" && !model.SortAscending, "Downloads opens in its default order");
        model.SortByColumn("Name");
        Wait(model.PendingSort);
        Wait(model.Refresh(showProgressRing: false));
        Check(model.SortColumn == "Name" && model.SortAscending, "Downloads watcher refresh retains ascending name sort");
        model.SortByColumn("Descending");
        Wait(model.PendingSort);
        Wait(model.Refresh(showProgressRing: true));
        Check(model.SortColumn == "Name" && !model.SortAscending, "Downloads manual refresh retains descending name sort");
    }

    private static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
    private static void CheckShortcuts(string root, Window owner, ExplorerViewModel model, WindowSettingsService settings,
        ExplorerTab tab, ListView list, Func<int> notifications)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var app = Application.Current;
        app.Resources.MergedDictionaries.Add((ResourceDictionary)System.Windows.Markup.XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"Light\" />"));
        app.Resources.MergedDictionaries.Add((ResourceDictionary)System.Windows.Markup.XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
        app.Resources.MergedDictionaries.Add(new ResourceDictionary
            { Source = new Uri("pack://application:,,,/FastExplorer;component/Controls/FileDataGridTemplate.xaml") });
        var source = System.Xml.Linq.XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/App.xaml")));
        System.Xml.Linq.XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        foreach (var element in source.Descendants().Where(e => e.Name.NamespaceName == "clr-namespace:FastExplorer.Helpers.Converter"))
            app.Resources[(string)element.Attribute(x + "Key")!] = Activator.CreateInstance(typeof(ExplorerTab).Assembly.GetType("FastExplorer.Helpers.Converter." + element.Name.LocalName)!)!;
        var pageModel = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: settings);
        tab.IsItemsLoaded = true;
        tab.CurrentPath = root;
        pageModel.Tabs.Add(tab); pageModel.SelectedTab = tab;
        var page = new FastExplorer.Views.Pages.ExplorerPage(pageModel);
        page.Loaded -= (RoutedEventHandler)page.GetType().GetMethod("ExplorerPage_Loaded", hidden)!.CreateDelegate(typeof(RoutedEventHandler), page);
        page.Content = list;
        owner.Content = page;
        Pump();
        var zip = Zip(root, "Shortcut", "one.txt", "two.txt");
        CheckShortcutAppearance(owner, model, zip);
        Wait(model.TryNavigateToPathAsync(root));
        model.QueueFileOperationChanges([zip]);
        Until(() => model.Items.Any(i => i.FullPath == zip));
        var selected = model.Items.First(i => i.FullPath == zip);
        list.SelectedItem = selected;
        model.SelectedItems.Clear(); model.SelectedItems.Add(selected); model.SelectedItem = selected;
        System.Windows.Input.Keyboard.Focus(list);
        var shortcut = page.GetType().GetMethod("TryExtractShortcut", hidden)!;
        bool Invoke(System.Windows.Input.ModifierKeys modifiers) => (bool)shortcut.Invoke(page, [System.Windows.Input.Key.E, modifiers])!;
        Check(!Invoke(System.Windows.Input.ModifierKeys.None), "Unmodified E does not extract");
        int before = notifications();
        Check(Invoke(System.Windows.Input.ModifierKeys.Control), "Ctrl+E handled");
        Until(() => notifications() == before + 1);
        Pump();
        Check(!Directory.Exists(Path.Combine(root, "Shortcut")), "Ctrl+E opens destination dialog; cancel does not extract");
        Check(Invoke(System.Windows.Input.ModifierKeys.Control | System.Windows.Input.ModifierKeys.Shift), "Ctrl+Shift+E handled");
        Until(() => File.Exists(Path.Combine(root, "Shortcut", "one.txt")));
        Check(notifications() == before + 1, "Smart keyboard extraction completes silently");
        owner.Content = list;
    }
    private static void Until(Func<bool> ready)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();
        while (!ready() && clock.Elapsed < TimeSpan.FromSeconds(20)) { Pump(); Thread.Sleep(5); }
        Check(ready(), "Asynchronous UI operation completed before timeout");
    }
    private static void Wait(Task task) { Until(() => task.IsCompleted); task.GetAwaiter().GetResult(); }

    private static void CheckShortcutAppearance(Window owner, ExplorerViewModel model, string zip)
    {
        Check(TryGetExtractionMode(System.Windows.Input.Key.E, System.Windows.Input.ModifierKeys.Control, out var normal) &&
            normal == ExtractionMode.ChooseDestination, "Ctrl+E maps to destination dialog");
        Check(TryGetExtractionMode(System.Windows.Input.Key.E, System.Windows.Input.ModifierKeys.Control | System.Windows.Input.ModifierKeys.Shift, out var smart) &&
            smart == ExtractionMode.Smart, "Ctrl+Shift+E maps to smart extraction");
        foreach (var theme in new[] { "Light", "Dark" })
        {
            var dictionary = (ResourceDictionary)System.Windows.Markup.XamlReader.Parse($"<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"{theme}\" />");
            Application.Current.Resources.MergedDictionaries.Add(dictionary);
            var foreground = (Brush)owner.FindResource("TextFillColorPrimaryBrush");
            var menu = new ContextMenu { PlacementTarget = owner };
            var longArchiveName = Path.Combine(Path.GetDirectoryName(zip)!, "FastExplorer.Msix.1.8.26.0_x64_bundle.msixupload.zip");
            var parent = (System.Windows.Controls.MenuItem)typeof(FilesContextMenuWrapper)
                .GetMethod("CreateExtractionMenu", BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null,
                    [new[] { longArchiveName }, owner, model, Brushes.White, Brushes.Gray, foreground, null!, menu])!;
            menu.Items.Add(parent);
            menu.Items.Add(new Wpf.Ui.Controls.MenuItem { Header = "Open (Compressed (zipped) Folder)" });
            menu.IsOpen = true;
            Pump();
            double parentWidth = menu.ActualWidth;
            parent.IsSubmenuOpen = true;
            Pump();
            Check(Math.Abs(menu.ActualWidth - parentWidth) < 0.5,
                theme + $": opening extraction submenu must not widen the parent menu ({parentWidth} -> {menu.ActualWidth})");
            foreach (var item in parent.Items.Cast<System.Windows.Controls.MenuItem>().Take(2))
            {
                var gesture = (TextBlock)item.Template.FindName("InputGesture", item);
                Check(gesture.Foreground == item.Foreground && gesture.FontSize == item.FontSize,
                    theme + ": shortcut uses readable command foreground and font size");
            }
            parent.IsSubmenuOpen = false;
            Pump();
            parent.IsSubmenuOpen = true;
            Pump();
            Check(Math.Abs(menu.ActualWidth - parentWidth) < 0.5,
                theme + ": reopening a long-name submenu must retain the parent width");
            menu.IsOpen = false;
            Pump();
            Application.Current.Resources.MergedDictionaries.Remove(dictionary);
        }
    }
}
