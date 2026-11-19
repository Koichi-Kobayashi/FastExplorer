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
            CheckAesZipExtraction(root);
            CheckArchiveCreation(root);
            CheckMenuAndSelection(root, multi);
            Console.WriteLine($"PASS: {checks} archive assertions");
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
        int focusedPasswordPrompts = 0;
        int focusedDestinationPrompts = 0;
        var monitor = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(30) };
        monitor.Tick += (_, _) =>
        {
            foreach (var message in app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().ToArray())
            {
                notifications++;
                if (message.Content is StackPanel prompt)
                {
                    if (prompt.Children.OfType<PasswordBox>().SingleOrDefault() is { } password)
                    {
                        Check(password.IsKeyboardFocusWithin, "Encrypted extraction opens with keyboard focus on the password");
                        focusedPasswordPrompts++;
                    }
                    else if (prompt.Children.OfType<TextBox>().SingleOrDefault() is { } destinationBox)
                    {
                        Check(destinationBox.IsKeyboardFocusWithin, "Destination-only extraction opens with keyboard focus on the path");
                        focusedDestinationPrompts++;
                    }
                }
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
        CheckCompressionMenu(app, root, owner, model, view);
        monitor.Start();
        var encryptedZip = Path.Combine(root, "Encrypted.zip");
        Wait(RunExtractionAsync([encryptedZip], ExtractionMode.Here, owner, model));
        Wait(RunExtractionAsync([encryptedZip], ExtractionMode.ChooseDestination, owner, model));
        Check(focusedPasswordPrompts == 2 && focusedDestinationPrompts == 1,
            "Extraction prompts focus the password when needed and the destination otherwise");
        monitor.Stop();
        model.CleanupTabResources();
        owner.Close();
        app.Shutdown();
    }

    private static void CheckAesZipExtraction(string root)
    {
        // 7-Zip AES-256 AE-2 fixture. It authenticates the contents even though the CRC is zero.
        var bytes = Convert.FromBase64String("UEsDBDMAAQBjAMkedF0AAAAAMAAAABQAAAAKAAsAc2VjcmV0LnR4dAGZBwACAEFFAwAA67hXdFwjKBzVZFLjIV1014DczTY6yq354coBAftmNCRjhC1WGIFk3yIO0+f7hFLWUEsBAj8AMwABAGMAyR50XQAAAAAwAAAAFAAAAAoALwAAAAAAAAAgAAAAAAAAAHNlY3JldC50eHQKACAAAAAAAAEAGABrbDNhV3jdAQAAAAAAAAAAAAAAAAAAAAABmQcAAgBBRQMAAFBLBQYAAAAAAQABAGcAAABjAAAAAAA=");
        var zip = Path.Combine(root, "AES.zip");
        var destination = Path.Combine(root, "aes-output");
        File.WriteAllBytes(zip, bytes);
        var result = ExtractArchiveForMode(zip, ExtractionMode.Here, destination, false,
            "test-password", _ => true, default, null);
        var extracted = Path.Combine(destination, "secret.txt");
        Check(result.Success && File.ReadAllText(extracted) == "AES archive contents",
            "7-Zip AES-256 AE-2 extracts despite its omitted CRC");

        int authOffset = 30 + BitConverter.ToUInt16(bytes, 26) + BitConverter.ToUInt16(bytes, 28) +
            (int)BitConverter.ToUInt32(bytes, 18) - 10;
        bytes[authOffset] ^= 1;
        File.WriteAllBytes(zip, bytes);
        File.WriteAllText(extracted, "existing");
        bool rejected = false;
        try
        {
            ExtractArchiveForMode(zip, ExtractionMode.Here, destination, false,
                "test-password", _ => true, default, null);
        }
        catch (SharpCompress.Common.InvalidFormatException) { rejected = true; }
        Check(rejected && File.ReadAllText(extracted) == "existing" &&
            !Directory.EnumerateDirectories(destination, ".fastexplorer-extract-*").Any(),
            "Bad AES authentication rejects extraction without replacing the destination");
    }

    private static void CheckArchiveCreation(string root)
    {
        var folder = Path.Combine(root, "圧縮テスト");
        var empty = Path.Combine(folder, "空");
        Directory.CreateDirectory(empty);
        var file = Path.Combine(folder, "@日本語 [1].txt");
        File.WriteAllText(file, "archive contents");
        string[] selection = [file, empty];
        var sevenZip = ArchiveCreation.CreateAsync(selection, new("result", ArchiveCreation.Format.SevenZip), null)
            .GetAwaiter().GetResult().Single();
        using (var archive = SharpCompress.Archives.SevenZip.SevenZipArchive.OpenArchive(sevenZip))
        {
            var entry = archive.Entries.Single(item => !item.IsDirectory);
            using var reader = new StreamReader(entry.OpenEntryStream());
            Check(entry.Key == Path.GetFileName(file) && reader.ReadToEnd() == "archive contents" &&
                archive.Entries.Any(item => item.IsDirectory && item.Key == "空"), "Managed 7z preserves Unicode names, bytes, and empty directories");
        }

        var large = Path.Combine(folder, "large.bin");
        var contents = new byte[1024 * 1024 + 123];
        new Random(42).NextBytes(contents);
        File.WriteAllBytes(large, contents);
        var split = ArchiveCreation.CreateAsync([large],
            new("split", ArchiveCreation.Format.SevenZip, ArchiveCreation.Level.Fast, SplitMiB: 1), null).GetAwaiter().GetResult();
        Check(split.Length == 2 && split[0].EndsWith(".7z.001") && new FileInfo(split[0]).Length == 1024 * 1024,
            "7z split size and file ordering");
        using (var joined = new MemoryStream())
        {
            foreach (var part in split)
            {
                using var input = File.OpenRead(part);
                input.CopyTo(joined);
            }
            joined.Position = 0;
            using var archive = SharpCompress.Archives.SevenZip.SevenZipArchive.OpenArchive(joined);
            Check(archive.Entries.Single().Size == new FileInfo(large).Length, "Split parts reassemble into a readable 7z archive");
        }

        var executable = ArchiveCreation.FindNativeCompressor(selection);
        if (executable == null)
        {
            Console.WriteLine("SKIP: no standard 7-Zip installation for encrypted creation assertions");
            return;
        }
        foreach (var format in Enum.GetValues<ArchiveCreation.Format>())
        {
            var password = format == ArchiveCreation.Format.Zip ? "Zip-test-secret" : "日本語の鍵";
            var path = ArchiveCreation.CreateAsync(selection, new("encrypted", format, Threads: 2, Password: password), executable)
                .GetAwaiter().GetResult().Single();
            var options = new SharpCompress.Readers.ReaderOptions { Password = password };
            using SharpCompress.Archives.IArchive archive = format == ArchiveCreation.Format.Zip
                ? SharpCompress.Archives.Zip.ZipArchive.OpenArchive(path, options)
                : SharpCompress.Archives.SevenZip.SevenZipArchive.OpenArchive(path, options);
            var entry = archive.Entries.Single(item => !item.IsDirectory);
            using var reader = new StreamReader(entry.OpenEntryStream());
            Check(entry.Key == Path.GetFileName(file) && reader.ReadToEnd() == "archive contents", $"{format} password and Unicode name round trip");
            if (format == ArchiveCreation.Format.Zip)
            {
                var destination = Path.Combine(folder, "native-zip-output");
                var extracted = ExtractArchiveForMode(path, ExtractionMode.Here, destination, false, password,
                    _ => true, default, null);
                Check(extracted.Success && File.ReadAllText(Path.Combine(destination, Path.GetFileName(file))) == "archive contents",
                    "FastExplorer extracts the encrypted ZIP created by its own compression service");
            }
        }
    }

    private static void CheckCompressionMenu(Application app, string root, Window owner, ExplorerViewModel model, ListView list)
    {
        var source = Path.Combine(root, "archive-source.txt");
        File.WriteAllText(source, "test");
        var menu = new ContextMenu { PlacementTarget = list };
        var factory = typeof(FilesContextMenuWrapper).GetMethod("CreateCompressionMenu", BindingFlags.NonPublic | BindingFlags.Static)!;
        var parent = (MenuItem)factory.Invoke(null, [new[] { source }, owner, model, Brushes.White, Brushes.Gray, Brushes.Black, null!, menu])!;
        Check(parent.Uid == "BuiltIn.Compress" && parent.Command == null && parent.Items.Count == 3,
            "Compression menu holds the dialog, ZIP, and 7z commands");
        menu.Items.Add(parent);
        menu.IsOpen = true;
        parent.IsSubmenuOpen = true;
        Pump();
        Check(parent.IsSubmenuOpen, "Compression submenu opens");
        var items = parent.Items.Cast<MenuItem>().ToArray();
        for (int i = 1; i < 3; i++)
        {
            string extension = i == 1 ? ".zip" : ".7z";
            Check(items[i].Header.ToString()!.Contains(Path.GetFileName(source) + extension), "Quick archive action names format and output");
            items[i].Command.Execute(null);
            Until(() => (list.SelectedItem as FileSystemItem)?.FullPath == source + extension);
            Check(list.IsKeyboardFocusWithin && !app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().Any(),
                "Successful compression focuses its archive without displaying a message");
        }

        var inspect = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(30) };
        inspect.Tick += (_, _) =>
        {
            if (app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().SingleOrDefault() is not { IsLoaded: true } dialog) return;
            inspect.Stop();
            var panel = (StackPanel)dialog.Content;
            var name = (Wpf.Ui.Controls.TextBox)((Grid)((StackPanel)((Border)panel.Children[0]).Child).Children[0]).Children[1];
            var settings = ((StackPanel)((Border)panel.Children[1]).Child).Children.Cast<Grid>()
                .Select(row => (ComboBox)row.Children[1]).ToArray();
            var encryption = (Expander)panel.Children[2];
            var password = (PasswordBox)((Grid)((StackPanel)((Border)encryption.Content).Child).Children[0]).Children[1];
            var memory = (Border)panel.Children[3];
            var memoryLines = ((StackPanel)memory.Child).Children.Cast<TextBlock>().ToArray();
            Check(name.Text == Path.GetFileName(source) && !settings[2].IsEnabled && !settings[3].IsEnabled,
                "ZIP dialog defaults and format-specific controls");
            Check(memory.Visibility == Visibility.Collapsed, "ZIP does not show the 7z memory estimate");
            var collapsedHeight = dialog.ActualHeight;
            encryption.IsExpanded = true;
            Pump();
            Check(password.IsVisible && password.ActualHeight > 0 && dialog.ActualHeight > collapsedHeight,
                "Expanding encryption grows the dialog and reveals the password row");
            if (settings[5].IsEnabled)
            {
                Check(password.IsEnabled && password.IsKeyboardFocusWithin && !dialog.IsPrimaryButtonEnabled,
                    "The password is directly editable and focused before creating an encrypted archive");
                password.Password = "鍵";
                Check(!dialog.IsPrimaryButtonEnabled, "ZIP rejects a non-ASCII password");
                password.Password = "archive-test";
                Check(dialog.IsPrimaryButtonEnabled, "A valid password enables creation");
            }
            encryption.IsExpanded = false;
            Check(password.Password.Length == 0 && dialog.IsPrimaryButtonEnabled, "Collapsing encryption clears the password");
            name.Text = "../invalid";
            Check(!dialog.IsPrimaryButtonEnabled, "Invalid archive name disables creation");
            name.Text = "custom-archive";
            settings[0].SelectedIndex = 1;
            Check(dialog.IsPrimaryButtonEnabled && settings[2].IsEnabled && settings[3].IsEnabled && settings[4].IsEnabled,
                "7z enables split, dictionary, and word size settings");
            Check(memory.Visibility == Visibility.Visible && memoryLines[0].Text.Contains("MiB") &&
                (memoryLines[1].Text.Contains("GiB") || memoryLines[1].Text.Contains("MiB")),
                "7z shows estimated usage and real available physical memory");
            var initialEstimate = memoryLines[0].Text;
            settings[3].SelectedIndex = settings[3].Items.Count - 1;
            Check(memoryLines[0].Text != initialEstimate, "Changing the dictionary updates the memory estimate");
            settings[3].SelectedIndex = 0;
            settings[2].SelectedIndex = 1;
            ((System.Windows.Input.ICommand)dialog.GetValue(Wpf.Ui.Controls.MessageBox.TemplateButtonCommandProperty))
                .Execute(Wpf.Ui.Controls.MessageBoxButton.Primary);
        };
        inspect.Start();
        items[0].Command.Execute(null);
        Until(() => (list.SelectedItem as FileSystemItem)?.FullPath == Path.Combine(root, "custom-archive.7z.001"));
        Check(!app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().Any(), "Detailed compression selects the first volume and completes silently");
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
