using System.IO;
using System.ComponentModel;
using System.Reflection;
using System.Security.Cryptography;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly JsonSerializerOptions Json = new() { WriteIndented = true };
    private sealed record Configuration(string Root, string Id, bool Split = false, string Tabs = "Top", string View = "Details", bool FirstColumnOnly = false, string Theme = "Light", string? GroupBy = null, string? Filter = null);
    // File mutations use the production service; only unrelated user tag DB work is excluded.
    private sealed class IsolatedModel(FileSystemService files, WindowSettingsService settings)
        : ExplorerViewModel(files, windowSettingsService: settings)
    {
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct) => Task.CompletedTask;
    }

    [STAThread]
    private static void Main(string[] args)
    {
        try { Run(args); }
        catch (Exception error)
        {
            // Fail visibly in the prepared fixture, including failures before Loaded.
            string configPath = args.Length == 1 ? Path.GetFullPath(args[0]) : Path.Combine(AppContext.BaseDirectory, "launch.json");
            var config = JsonSerializer.Deserialize<Configuration>(File.ReadAllText(configPath))!;
            File.WriteAllText(Path.Combine(config.Root, "host-failure.txt"), error.ToString());
        }
    }

    private static void Run(string[] args)
    {
        string configPath = args.Length == 1 ? Path.GetFullPath(args[0]) : Path.Combine(AppContext.BaseDirectory, "launch.json");
        var config = JsonSerializer.Deserialize<Configuration>(File.ReadAllText(configPath))!;
        string root = Path.GetFullPath(config.Root);
        string repository = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../"));
        string allowed = Path.Combine(repository, "logs", "gui-e2e") + Path.DirectorySeparatorChar;
        if (!root.StartsWith(allowed, StringComparison.OrdinalIgnoreCase) ||
            !File.Exists(Path.Combine(root, "fixture.json"))) throw new InvalidOperationException("A prepared, isolated GUI fixture is required.");
        string statePath = Path.Combine(root, "ui-state.json");
        var app = new FastExplorer.App(); app.InitializeComponent();
        var themeAssembly = Assembly.Load("Wpf.Ui");
        var themeType = themeAssembly.GetType("Wpf.Ui.Appearance.ApplicationTheme")!;
        themeAssembly.GetType("Wpf.Ui.Appearance.ApplicationThemeManager")!.GetMethods()
            .Single(m => m.Name == "Apply" && m.GetParameters().Length == 3)
            .Invoke(null, new object[] { Enum.Parse(themeType, config.Theme), Type.Missing, false });
        // Use the compiled production App resources, without resident startup/restore/exit.
        app.Startup -= (StartupEventHandler)Delegate.CreateDelegate(typeof(StartupEventHandler), app,
            typeof(FastExplorer.App).GetMethod("OnStartup", Private | BindingFlags.DeclaredOnly)!);
        app.Exit -= (ExitEventHandler)Delegate.CreateDelegate(typeof(ExitEventHandler), app,
            typeof(FastExplorer.App).GetMethod("OnExit", Private | BindingFlags.DeclaredOnly)!);
        app.ShutdownMode = ShutdownMode.OnMainWindowClose;
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var settings = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        var settingsPath = typeof(WindowSettingsService).GetField("_settingsFilePath", Private)!;
        string originalSettingsPath = (string)settingsPath.GetValue(settings)!;
        byte[]? originalSettings = File.Exists(originalSettingsPath) ? File.ReadAllBytes(originalSettingsPath) : null;
        settingsPath.SetValue(settings, Path.Combine(root, "settings.json"));
        typeof(WindowSettingsService).GetField("_settings", Private)!.SetValue(settings, new WindowSettings {
            IsNetworkPlacesWidgetEnabled = false, IsQuickAccessWidgetEnabled = false, IsRecentFilesWidgetEnabled = false,
            IsSplitPaneEnabled = config.Split, TabDisplayMode = Enum.Parse<TabDisplayMode>(config.Tabs)
        });
        typeof(WindowSettingsService).GetField("_preserveUnreadSettings", Private)!.SetValue(settings, false);
        var files = new FileSystemService((_, _) => { });
        var owner = new ExplorerPageViewModel(files, windowSettingsService: settings) {
            IsSplitPaneEnabled = config.Split, TabDisplayMode = Enum.Parse<TabDisplayMode>(config.Tabs),
            IsRowSelectionFirstColumnOnly = config.FirstColumnOnly
        };
        var models = new List<ExplorerViewModel>();
        ExplorerTab Tab(string path)
        {
            var model = new IsolatedModel(files, settings) { IsHomePage = false, ViewMode = Enum.Parse<ViewMode>(config.View) };
            models.Add(model);
            var tab = new ExplorerTab { Title = Path.GetFileName(path), CurrentPath = path, IsItemsLoaded = true, ViewModel = model };
            typeof(ExplorerPageViewModel).GetMethod("AttachPropertyChangedHandler", Private)!.Invoke(owner, [tab, model]);
            return tab;
        }
        var source = Tab(Path.Combine(root, "source")); var target = Tab(Path.Combine(root, "target"));
        if (config.Split)
        {
            owner.LeftPaneTabs.Add(source); owner.SelectedLeftPaneTab = source;
            owner.RightPaneTabs.Add(target); owner.SelectedRightPaneTab = target;
        }
        else { owner.Tabs.Add(source); owner.Tabs.Add(target); owner.SelectedTab = source; }
        var page = new ExplorerPage(owner);
        typeof(ExplorerPage).GetField("_cachedWindowSettingsService", Private)!.SetValue(page, settings);
        var window = new Window { Title = "Fast Explorer GUI E2E " + config.Id, Content = page,
            Width = 1200, Height = 760, Left = 40, Top = 40 };
        app.MainWindow = window;
        bool ready = false;
        var grids = new List<DataGrid>();
        // NavigateToItem records a file here only after ShellExecuteEx succeeds.
        var recentFiles = typeof(ExplorerViewModel).GetField("_recentFiles", Private)!;
        object GridState(DataGrid grid) => new {
            Selected = (grid.SelectedItem as FileSystemItem)?.Name,
            Current = (grid.CurrentItem as FileSystemItem)?.Name,
            Cell = (grid.CurrentCell.Item as FileSystemItem)?.Name,
            FocusedRow = grid.IsKeyboardFocusWithin
                ? FocusedRowName()
                : null,
            grid.IsKeyboardFocusWithin,
            Editing = (grid.ItemsSource as IEditableCollectionView)?.IsEditingItem
        };
        void InputTrace(string stage)
        {
            if (!ready) return;
            File.AppendAllText(Path.Combine(root, "input-events.jsonl"), JsonSerializer.Serialize(new {
                Time = DateTime.UtcNow, Stage = stage, Focus = Keyboard.FocusedElement?.GetType().Name,
                Editing = typeof(ExplorerPage).GetField("_isRenaming", Private)!.GetValue(page),
                Committing = typeof(ExplorerPage).GetField("_isCommittingRename", Private)!.GetValue(page),
                Selection = source.ViewModel.SelectedItems.Select(i => i.FullPath).ToArray(),
                Grids = grids.Where(grid => grid.IsVisible).Select(GridState).ToArray()
            }) + Environment.NewLine);
        }
        window.AddHandler(Keyboard.PreviewKeyDownEvent, new KeyEventHandler((_, e) => InputTrace($"Key:{e.Key},handled={e.Handled}")), true);
        window.AddHandler(Keyboard.KeyDownEvent, new KeyEventHandler((_, e) => InputTrace($"Bubble:{e.Key},handled={e.Handled}")), true);
        window.AddHandler(Keyboard.GotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler((_, _) => InputTrace("Focus")), true);
        int cancellationExceptions = 0, missingExceptions = 0, diagnosticExceptions = 0;
        var exceptionGate = new object();
        void ObserveException(object? sender, System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs args)
        {
            if (!ready) return;
            bool cancellation = args.Exception is OperationCanceledException;
            bool missing = args.Exception is FileNotFoundException or DirectoryNotFoundException &&
                args.Exception.Message.Contains(root, StringComparison.OrdinalIgnoreCase);
            bool propertyFailure = false;
#if DEBUG
            propertyFailure = args.Exception is InvalidOperationException or TargetInvocationException;
#endif
            if (!cancellation && !missing && !propertyFailure) return;
            lock (exceptionGate)
            {
                if (cancellation) cancellationExceptions++;
                else if (missing) missingExceptions++;
                if (++diagnosticExceptions <= 40)
                    File.AppendAllText(Path.Combine(root, "exception-diagnostics.txt"),
                        $"{DateTime.UtcNow:O}; thread={Environment.CurrentManagedThreadId}; apartment={Thread.CurrentThread.GetApartmentState()}" +
                        Environment.NewLine + args.Exception + Environment.NewLine + new System.Diagnostics.StackTrace(true) + Environment.NewLine);
            }
        }
        AppDomain.CurrentDomain.FirstChanceException += ObserveException;
        string? lastState = null;
        int[]? lastRenderedCounts = null;
        void ObserveRenderedRows(object? sender, EventArgs args)
        {
            if (!ready) return;
            var counts = models.Select(model => model.FilteredItemsView?.Cast<FileSystemItem>().Count() ?? 0).ToArray();
            if (lastRenderedCounts?.SequenceEqual(counts) == true) return;
            File.AppendAllText(Path.Combine(root, "rendered-row-counts.jsonl"),
                JsonSerializer.Serialize(new { Time = DateTime.UtcNow, Counts = counts }) + Environment.NewLine);
            lastRenderedCounts = counts;
        }
        void Observe()
        {
            // Observation only. No incoming commands, key replay, or direct file operations.
            var state = new {
                config.Id, ready, config.Split, TabPlacement = config.Tabs, config.View,
                owner.ActivePane, Focus = Keyboard.FocusedElement?.GetType().Name,
                FocusName = (Keyboard.FocusedElement as FrameworkElement)?.Name,
                FocusText = (Keyboard.FocusedElement as System.Windows.Controls.TextBox)?.Text,
                FocusSelectionStart = (Keyboard.FocusedElement as System.Windows.Controls.TextBox)?.SelectionStart,
                FocusSelectionLength = (Keyboard.FocusedElement as System.Windows.Controls.TextBox)?.SelectionLength,
                FocusCaretIndex = (Keyboard.FocusedElement as System.Windows.Controls.TextBox)?.CaretIndex,
                Renaming = typeof(ExplorerPage).GetField("_isRenaming", Private)!.GetValue(page),
                CommittingRename = typeof(ExplorerPage).GetField("_isCommittingRename", Private)!.GetValue(page),
                CancellationExceptions = Volatile.Read(ref cancellationExceptions),
                MissingExceptions = Volatile.Read(ref missingExceptions),
                KeyboardModifiers = Keyboard.Modifiers.ToString(),
                Grids = grids.Where(grid => grid.IsVisible).Select(GridState).ToArray(),
                Tabs = models.Select(model => new {
                    model.CurrentPath, model.IsLoading, model.IsHomePage, model.SearchText,
                    Rows = model.FilteredItemsView?.Cast<FileSystemItem>().Select(item => item.Name).ToArray(),
                    Selected = model.SelectedItems.Select(item => item.Name).ToArray(),
                    LastOpenedFile = ((List<FileSystemItem>)recentFiles.GetValue(model)!).FirstOrDefault()?.FullPath,
                    model.StatusSelectionText, model.StatusBarText
                }).ToArray()
            };
            string content = JsonSerializer.Serialize(state, Json);
            if (content != lastState)
            {
                File.WriteAllText(statePath + ".tmp", content);
                File.Move(statePath + ".tmp", statePath, true); lastState = content;
            }
        }
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(150) };
        timer.Tick += (_, _) => Observe();
        window.Loaded += async (_, _) => {
            try
            {
                await source.ViewModel.NavigateToDirectoryAsync(source.CurrentPath);
                await target.ViewModel.NavigateToDirectoryAsync(target.CurrentPath);
                if (config.GroupBy is { } groupBy) source.ViewModel.SetGroupBy(groupBy);
                if (config.Filter is { } filter) source.ViewModel.SearchText = filter;
                foreach (var grid in VisualChildren<DataGrid>(page).Where(grid => grid.DataContext is ExplorerTab))
                {
                    grids.Add(grid);
                    grid.AddHandler(Keyboard.PreviewKeyDownEvent, new KeyEventHandler((_, e) =>
                        InputTrace($"GridPreview:{e.Key},handled={e.Handled}")), true);
                    grid.CellEditEnding += (_, e) => InputTrace($"CellEditEnding:{e.EditAction},cancel={e.Cancel}");
                    grid.RowEditEnding += (_, e) => InputTrace($"RowEditEnding:{e.EditAction},cancel={e.Cancel}");
                }
                source.ViewModel.ItemsViewRefreshing += (_, _) => InputTrace("ViewRefreshing");
                source.ViewModel.ItemsViewRefreshed += (_, _) => InputTrace("ViewRefreshed");
                ready = true; Observe(); timer.Start();
                System.Windows.Media.CompositionTarget.Rendering += ObserveRenderedRows;
            }
            catch (Exception error) { File.WriteAllText(Path.Combine(root, "host-failure.txt"), error.ToString()); }
        };
        window.Closed += (_, _) => {
            timer.Stop();
            System.Windows.Media.CompositionTarget.Rendering -= ObserveRenderedRows;
            AppDomain.CurrentDomain.FirstChanceException -= ObserveException;
            foreach (var model in models) typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(model, null);
            bool preserved = originalSettings == null ? !File.Exists(originalSettingsPath) :
                File.Exists(originalSettingsPath) && File.ReadAllBytes(originalSettingsPath).SequenceEqual(originalSettings);
            File.WriteAllText(Path.Combine(root, "host-exit.json"), JsonSerializer.Serialize(new { UserSettingsPreserved = preserved }, Json));
        };
        app.Run(window);
    }

    private static string? FocusedRowName()
    {
        for (var element = Keyboard.FocusedElement as Visual; element != null;
            element = VisualTreeHelper.GetParent(element) as Visual)
            if (element is DataGridRow { Item: FileSystemItem item }) return item.Name;
        return null;
    }

    private static IEnumerable<T> VisualChildren<T>(DependencyObject parent) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) yield return match;
            foreach (var descendant in VisualChildren<T>(child)) yield return descendant;
        }
    }
}
