using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static int _checks;
    private static bool _commandNavigationOnly;
    private static readonly List<ExplorerViewModel> Models = new();

    [STAThread]
    private static void Main(string[] args)
    {
        using var exceptionTrace = args.Contains("--trace-exceptions") ? new StartupExceptionTrace() : null;
        if (args is ["--tab-transfer-child", var payload])
        {
            CheckTransferChild(payload);
            return;
        }
        _commandNavigationOnly = args.Contains("--command-navigation-only");
        var testRootArg = Array.IndexOf(args, "--test-root");
        var testBase = testRootArg >= 0 ? Path.GetFullPath(args[testRootArg + 1]) : Path.TrimEndingDirectorySeparator(Path.GetTempPath());
        var root = Path.Combine(testBase, "FastExplorer-tabs-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        if (args.Contains("--without-chappy-grid-behaviors"))
            EventManager.RegisterClassHandler(typeof(DataGrid), FrameworkElement.LoadedEvent,
                new RoutedEventHandler((sender, _) =>
                {
                    var grid = (DataGrid)sender;
                    foreach (var typeName in new[] { "BoxSelectBehavior", "DataGridDragDropBehavior", "TypeAheadSearchBehavior" })
                    {
                        var behavior = Type.GetType($"Chappy.Wpf.Controls.Behaviors.{typeName}, Chappy.Wpf.Controls", throwOnError: true)!;
                        var enabled = (DependencyProperty)behavior.GetField("IsEnabledProperty")!.GetValue(null)!;
                        grid.SetCurrentValue(enabled, false);
                    }
                }));
        if (args.Contains("--without-details-columns"))
            EventManager.RegisterClassHandler(typeof(DataGrid), FrameworkElement.LoadedEvent,
                new RoutedEventHandler((sender, _) => FastExplorer.Helpers.DetailsColumnBehavior.SetEnabled((DataGrid)sender, false)));
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        // Commands also resolve SettingsViewModel through App.Services. Redirect that shared
        // service before creating any test ViewModel so it cannot persist real user preferences.
        var sharedSettings = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        var userSettingsPath = (string)GetField(sharedSettings, "_settingsFilePath")!;
        var userSettingsBytes = File.Exists(userSettingsPath) ? File.ReadAllBytes(userSettingsPath) : null;
        var userSettingsWriteTime = File.Exists(userSettingsPath) ? File.GetLastWriteTimeUtc(userSettingsPath) : DateTime.MinValue;
        SetField(sharedSettings, "_settingsFilePath", Path.Combine(root, "application-settings.json"));
        SetField(sharedSettings, "_settings", new WindowSettings());
        try
        {
            Exception? navigationFailure = null;
            var service = FakeService(Path.Combine(root, "settings.json"));
            if (args.Contains("--permanent-delete-only"))
            {
                CheckPermanentDeleteDialogs(app, service, root, args);
            }
            else if (args.Contains("--fast-data-grid-trial-only"))
            {
                CheckFastDataGridDetails(app, service, root);
            }
            else if (Array.IndexOf(args, "--right-pane-navigation") is >= 0 and var pathArg)
            {
                if (pathArg + 1 >= args.Length) throw new ArgumentException("Specify a folder for --right-pane-navigation.");
                CheckRightPaneNavigation(app, service, root, Path.GetFullPath(args[pathArg + 1]));
            }
            else if (args.Contains("--trial-first-layout-only"))
            {
                CheckFastGridFirstLayout(app, service, root);
            }
            else if (args.Contains("--tab-history-only"))
            {
                CheckTabSelectionHistory(service, root);
            }
            else if (args.Contains("--side-tab-performance"))
            {
                ConfigureLayoutTheme(app, "Light");
                ConfigurePageResources(app);
                CheckSideTabVirtualization(service, args.Contains("--baseline"), args.Contains("--legacy-scroll-template"));
            }
            else if (args.Contains("--side-tab-keys-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckSideTabKeys(service);
            }
            else if (args.Contains("--side-tab-scroll-only"))
            {
                CheckLayout(app, service, args.Contains("--dark") ? "Dark" : "Light");
                ConfigurePageResources(app);
                CheckSplitSideTabScroll(service);
            }
            else if (args.Contains("--tab-history-window") || args.Contains("--side-tab-history-keys-only") ||
                args.Contains("--first-window-frame-only"))
            {
                string theme = args.Contains("--dark") ? "Dark" : "Light";
                CheckLayout(app, service, theme);
                ConfigurePageResources(app);
                CheckTabHistoryWindow(service, theme, root, args);
            }
            else if (args.Contains("--settings-navigation-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckSettingsNavigation(app, service);
                }
            }
            else if (args.Contains("--tab-file-drop-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckTabFileDrops(root, theme);
                }
            }
            else if (args.Contains("--folder-sort-only"))
            {
                CheckLayout(app, service, "Light"); ConfigurePageResources(app);
                CheckFolderSortSetting(root, service);
            }
            else if (args.Contains("--automation-lifetime-only"))
            {
                CheckAutomationDiagnostics();
            }
            else if (args.Contains("--home-automation-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckHomeItemAutomation(service, root);
            }
            else if (args.Contains("--side-context-only") || args.Contains("--interactive-side-context") ||
                args.Contains("--side-context-ascending-only") || args.Contains("--interactive-side-context-ascending"))
            {
                CheckLayout(app, service, "Light"); ConfigurePageResources(app);
                CheckSideContextMenus(app, service,
                    args.Contains("--interactive-side-context") || args.Contains("--interactive-side-context-ascending"),
                    args.Contains("--side-context-ascending-only") || args.Contains("--interactive-side-context-ascending"));
            }
            else if (args.Contains("--favorite-tooltip-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme); ConfigurePageResources(app);
                    CheckFavoriteTooltip(app, root, theme);
                }
            }
            else if (args.Contains("--side-insertion-only"))
            {
                CheckSideTabInsertion(root);
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme); ConfigurePageResources(app);
                    CheckPage(app, service, theme);
                    foreach (var position in new[] { SideTabInsertionPosition.End, SideTabInsertionPosition.AfterSelected })
                    {
                        service.SetSideTabInsertionPosition(position);
                        CheckSideAddButton(app, service, theme, false);
                    }
                }
            }
            else if (args.Contains("--side-add-only") || args.Contains("--interactive-side-add"))
            {
                foreach (var theme in args.Contains("--interactive-side-add") ? new[] { "Light" } : new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme); ConfigurePageResources(app);
                    CheckSideAddButton(app, service, theme, args.Contains("--interactive-side-add"));
                }
                if (!args.Contains("--interactive-side-add")) CheckDelayedRestoration(service);
            }
            else if (args.Contains("--splitter-resize-only"))
            {
                CheckLayout(app, service, "Light"); ConfigurePageResources(app);
                CheckSplitterResize(service);
            }
            else if (args.Contains("--recycle-com-lifetime-only"))
            {
                CheckRecycleComLifetime(root);
            }
            else if (args.Contains("--startup-warnings-only"))
            {
                CheckLayout(app, service, "Light"); ConfigurePageResources(app);
                CheckProgressRingWarnings(app, root, !args.Contains("--observe-only"));
            }
            else if (args.Contains("--native-uistatus-page"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme); ConfigurePageResources(app);
                    CheckNativeUiStatusPage(root, theme);
                }
            }
            else if (args.Contains("--batch-restore-display-only"))
            {
                CheckBatchRestoreDisplay(root, 7, partialFailure: true);
                CheckBatchRestoreDisplay(root, 107, partialFailure: false);
            }
            else if (args.Contains("--deleted-refresh-only"))
            {
                CheckDeletedRefresh(root);
            }
            else if (args.Contains("--grid-rename-only") || args.Contains("--rename-editing-keys-only") ||
                args.Contains("--rename-navigation-escape-only") ||
                args.Contains("--new-folder-only") || args.Contains("--rename-pending-input-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckGridRename(service, root, args.Contains("--rename-editing-keys-only"), args.Contains("--new-folder-only"),
                        args.Contains("--rename-navigation-escape-only"));
                }
            }
            else if (args.Contains("--cell-click-selection-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckCellClickSelection(service);
                }
            }
            else if (args.Contains("--deleted-directional-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckDeletedDirectional(service, root);
            }
            else if (args.Contains("--directional-focus-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckDirectionalFocus(service);
            }
            else if (args.Contains("--non-name-focus-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckNonNameClickFocus(service);
            }
            else if (args.Contains("--dialog-focus-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckDialogFocus(service);
            }
            else if (args.Contains("--select-all-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckSelectAll(service);
            }
            else if (args.Contains("--virtual-folder-menus-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckVirtualFolderMenus(root, service);
            }
            else if (args.Contains("--pane-shortcuts-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckPaneRefreshAndRecycleRename(root, service);
            }
            else if (args.Contains("--pane-selection-only"))
            {
                CheckPaneSelectionAfterMove(root);
            }
            else if (args.Contains("--window-tab-transfer-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckWindowTabTransfer(root, service);
            }
            else if (args.Contains("--pane-boundary-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckPaneBoundaryClicks(service, theme);
                }
            }
            else if (args.Contains("--background-image-only"))
            {
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
                    "<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"Light\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
                    "<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                CheckBackgroundImage(root);
            }
            else if (args.Contains("--group-drop-crash-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckGroupDropMembershipMove(app, service, theme);
                }
            }
            else if (args.Contains("--tab-interactions-only"))
            {
                CheckTabLocks(root);
                CheckLockedNavigation(root);
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckPage(app, service, theme);
                    CheckTabGroups(app, root, theme);
                    CheckSideDropFixes(app, service, theme);
                    CheckGroupDropMembershipMove(app, service, theme);
                    CheckPaneGroupDropFixes(app, root, theme);
                    ConfigurePageResources(app);
                    CheckPaneTabMoves(app, root, theme);
                    CheckClosedTabMenus(app, root, theme);
                }
                CheckDelayedRestoration(service);
                CheckClosedTabs(root);
                CheckWiring();
            }
            else if (args.Contains("--tab-wiring-only"))
            {
                CheckWiring();
            }
            else if (args.Contains("--known-folder-titles-only"))
            {
                CheckKnownFolderTitles(app, root);
            }
            else if (args.Contains("--downloads-date-groups-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckDownloadsDateGroups(root, service);
                }
            }
            else if (args.Contains("--side-append-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckSideAppendDrops(root, theme);
                }
            }
            else if (args.Contains("--side-drop-fixes-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckSideDropFixes(app, service, theme);
                    CheckGroupDropMembershipMove(app, service, theme);
                    ConfigurePageResources(app);
                    CheckPaneGroupDropFixes(app, root, theme);
                }
            }
            else if (args.Contains("--navigation-overlay-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckNavigationOverlay(theme);
                }
            }
            else if (args.Contains("--network-devices-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckNetworkDevices(app, root, theme);
                }
            }
            else if (args.Contains("--navigation-focus-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckNavigationFocusLayouts(root, service);
            }
            else if (args.Contains("--mouse-history-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckMouseHistoryNavigation(app, root, theme);
                }
            }
            else if (args.Contains("--file-sort-dialog-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckFileSortDialog(app, root, theme);
                    CheckDialogEscape();
                    CheckMessageBoxPresentation(app, theme);
                }
            }
            else if (args.Contains("--message-box-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckMessageBoxPresentation(app, theme);
                    CheckUpdateMessageBoxes(app, service);
                }
            }
            else if (args.Contains("--progress-dialog-theme-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckProgressDialogTheme(service, theme);
                }
            }
            else if (args.Contains("--breadcrumb-edit-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckBreadcrumbEditing(app, root, theme);
                }
            }
            else if (args.Contains("--pane-moves-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckPaneTabMoves(app, root, theme);
                }
            }
            else if (args.Contains("--file-double-click-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckFileDoubleClick(root, service);
            }
            else if (args.Contains("--folder-tags-startup-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckStartupTabTags(service, root);
            }
            else if (args.Contains("--folder-tags-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckFolderTags(app, service, root, theme);
                }
            }
            else if (args.Contains("--folder-column-widths-only"))
            {
                CheckFolderWidthStore(root);
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckFolderWidthViews(root, theme);
                }
            }
            else if (args.Contains("--sort-indicators-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    if (theme == "Dark") app.Resources.MergedDictionaries.Add(new ResourceDictionary {
                        Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/DarkThemeResources.xaml")
                    });
                    CheckSortIndicators(root, service, theme);
                }
            }
            else if (args.Contains("--single-pane-cloud-status-only") || args.Contains("--cloud-status-columns-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckCloudStatusColumns(root, theme, includeSplit: args.Contains("--cloud-status-columns-only"));
                }
            }
            else if (args.Contains("--details-columns-only"))
            {
                CheckDetailsColumnPersistence(root);
                CheckFolderWidthStore(root);
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckFolderWidthViews(root, theme);
                    CheckDetailsColumns(root, theme);
                    CheckCloudStatusColumns(root, theme);
                }
            }
            else if (args.Contains("--header-context-only") || args.Contains("--header-grid-lines-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    if (theme == "Dark") app.Resources.MergedDictionaries.Add(new ResourceDictionary {
                        Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/DarkThemeResources.xaml")
                    });
                    CheckHeaderContextMenus(service, theme, gridLinesOnly: args.Contains("--header-grid-lines-only"));
                    if (args.Contains("--header-grid-lines-only")) CheckAuxiliaryGridHeaders(root, theme);
                }
            }
            else if (args.Contains("--improvements-only"))
            {
                CheckLockedNavigation(root);
                CheckGridLineSettings(root);
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckNavigationOverlay(theme);
                    CheckDialogEscape();
                    CheckPage(app, service, theme);
                }
            }
            else if (args.Contains("--restored-startup-only"))
            {
                CheckRestoredStartup(app, service, root);
            }
            else if (args.Contains("--split-reopen-only"))
            {
                CheckSplitReopen(root);
            }
            else if (args.Contains("--split-startup-only"))
            {
                CheckActualPaneStartup(app, service, root, args.Contains("--pane-counts") ? new[] { 10, 50, 200, 1000 } : new[] { 3000 });
            }
            else if (args.Contains("--interactive-command-navigation"))
            {
                CheckLayout(app, service, "Light");
                RunCommandNavigationWindow(app, service, root, args.Contains("--split"));
            }
            else if (args.Contains("--page-layout-only") || _commandNavigationOnly)
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckNavigationHeaderSynchronization(service, root);
                    CheckPage(app, service, theme);
                }
            }
            else if (args.Contains("--density-only"))
            {
                CheckLayout(app, service, "Light");
                ConfigurePageResources(app);
                CheckDisplayDensity(app, root);
            }
            else if (args.Contains("--closed-tabs-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckClosedTabMenus(app, root, theme);
                }
                CheckClosedTabs(root);
            }
            else if (args.Contains("--groups-only"))
            {
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    ConfigurePageResources(app);
                    CheckTabGroups(app, root, theme);
                    CheckSideDropFixes(app, service, theme);
                    CheckGroupDropMembershipMove(app, service, theme);
                    CheckPaneGroupDropFixes(app, root, theme);
                    ConfigurePageResources(app);
                    CheckPaneTabMoves(app, root, theme);
                    CheckClosedTabMenus(app, root, theme);
                }
            }
            else
            {
                CheckTooltip();
                CheckSideTabInsertion(root);
                CheckSession(service);
                CheckKnownFolderTitles(app, root);
                try { CheckNavigation(service, root); }
                catch (Exception ex) when (args.Contains("--continue-on-failure"))
                {
                    navigationFailure = ex;
                    Console.WriteLine("FAIL (continuing remaining checks): " + ex.Message);
                }
                CheckTabLocks(root);
                CheckLockedNavigation(root);
                CheckGridLineSettings(root);
                foreach (var theme in new[] { "Light", "Dark" })
                {
                    CheckLayout(app, service, theme);
                    CheckNavigationOverlay(theme);
                    CheckDialogEscape();
                    CheckNavigationPaneRestore(theme);
                    CheckMessageBoxPresentation(app, theme);
                    ConfigurePageResources(app);
                    CheckMouseHistoryNavigation(app, root, theme);
                    if (theme == "Light") CheckNavigationFocusLayouts(root, service);
                    CheckHomeItemAutomation(service, root);
                    CheckPage(app, service, theme);
                    CheckSplitSideTabScroll(service);
                    CheckNetworkDevices(app, root, theme);
                    CheckDisplayDensity(app, root);
                    CheckTabFileDrops(root, theme);
                    CheckTabGroups(app, root, theme);
                    CheckSideDropFixes(app, service, theme);
                    CheckGroupDropMembershipMove(app, service, theme);
                    CheckPaneGroupDropFixes(app, root, theme);
                    ConfigurePageResources(app);
                    CheckPaneTabMoves(app, root, theme);
                    CheckBreadcrumbEditing(app, root, theme);
                    CheckClosedTabMenus(app, root, theme);
                }
                CheckTabSelectionHistory(service, root);
                CheckDelayedRestoration(service);
                CheckClosedTabs(root);
                CheckWiring();
            }
            Assert(userSettingsBytes == null ? !File.Exists(userSettingsPath) :
                File.ReadAllBytes(userSettingsPath).SequenceEqual(userSettingsBytes) && File.GetLastWriteTimeUtc(userSettingsPath) == userSettingsWriteTime,
                "Regression tests leave real user settings byte-for-byte unchanged");
            if (navigationFailure != null)
                throw new Exception($"Completed {_checks} checks; startup navigation regression failed. Remaining checks passed.", navigationFailure);
            Console.WriteLine($"PASS: {_checks} tab display checks (state, panes, session, tooltips, widths, scrolling, commands and Light/Dark WPF layouts).");
        }
        finally
        {
            foreach (var model in Models)
                typeof(ExplorerViewModel).GetMethod("CleanupTabResources", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(model, null);
            Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
            if (Path.GetDirectoryName(root) != testBase) throw new Exception("Unexpected test path");
            app.Shutdown();
            Directory.Delete(root, true);
        }
    }

    private static WindowSettingsService FakeService(string path)
    {
        var service = (WindowSettingsService)RuntimeHelpers.GetUninitializedObject(typeof(WindowSettingsService));
        SetField(service, "_settingsFilePath", path);
        SetField(service, "_settings", new WindowSettings());
        return service;
    }

    private static void CheckTooltip()
    {
        var tab = new ExplorerTab();
        int notifications = 0;
        tab.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(ExplorerTab.ParentPath)) notifications++; };
        foreach (var pair in new[]
        {
            ("C:\\Users\\kobayashi\\Pictures\\page", "C:\\Users\\kobayashi\\Pictures"),
            ("D:\\Test", "D:\\"), ("D:\\Test\\", "D:\\"), ("D:\\", "D:\\"),
            ("\\\\server\\share\\folder", "\\\\server\\share"), ("", "")
        })
        {
            tab.CurrentPath = pair.Item1;
            Assert(tab.ParentPath == pair.Item2, "Parent tooltip: " + pair.Item1);
        }
        Assert(notifications == 6, "Parent tooltip notifies on every path change");
    }

    private static ExplorerTab Tab(string title, WindowSettingsService service)
    {
        var model = new ExplorerViewModel(new FileSystemService(), windowSettingsService: service);
        Models.Add(model);
        return new ExplorerTab { Title = title, CurrentPath = "shell:RecycleBinFolder", ViewModel = model, IsItemsLoaded = true };
    }

    private static void CheckSession(WindowSettingsService service)
    {
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Selected", service);
        vm.Tabs.Add(tab);
        vm.SelectedTab = tab;
        var back = (Stack<string>)GetField(tab.ViewModel, "_backHistory")!;
        var forward = (Stack<string>)GetField(tab.ViewModel, "_forwardHistory")!;
        back.Push("D:\\History"); forward.Push("D:\\Forward");
        var settingsVm = new SettingsViewModel(service);
        foreach (var mode in new[] { TabDisplayMode.Side, TabDisplayMode.Top, TabDisplayMode.Side })
        {
            settingsVm.TabDisplayMode = mode;
            Assert(vm.TabDisplayMode == mode && vm.SelectedTab == tab && vm.Tabs[0] == tab, "Mode preserves collection and selected tab");
            Assert(back.Peek() == "D:\\History" && forward.Peek() == "D:\\Forward", "Mode preserves history");
        }
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top);
        Assert(settingsVm.TabDisplayMode == TabDisplayMode.Top, "Context menu command updates settings view model");
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        vm.ToggleSplitPaneCommand.Execute(null);
        Assert(vm.TabDisplayMode == TabDisplayMode.Side && vm.SelectedLeftPaneTab == tab, "Side Single to Split");
        vm.ToggleSplitPaneCommand.Execute(null);
        Assert(vm.TabDisplayMode == TabDisplayMode.Side && vm.SelectedTab == tab && vm.RightPaneTabs.Count == 1, "Side Split to Single preserves dormant right-pane tabs");
        for (int i = 0; i < 3; i++) { vm.ToggleSplitPaneCommand.Execute(null); vm.ToggleSplitPaneCommand.Execute(null); }
        Assert(vm.TabDisplayMode == TabDisplayMode.Side && vm.SelectedTab == tab, "Repeated split changes preserve display mode");

        var settings = service.GetSettings();
        settings.TabPaths = new() { "shell:RecycleBinFolder", "shell:MyComputerFolder", "shell:RecycleBinFolder" };
        settings.SelectedTabIndex = 2;
        settings.LeftPaneTabPaths = new(settings.TabPaths);
        settings.RightPaneTabPaths = new() { "shell:MyComputerFolder", "shell:RecycleBinFolder" };
        settings.SelectedLeftPaneTabIndex = 1;
        settings.SelectedRightPaneTabIndex = 1;
        service.SaveSettings(settings);
        var json = File.ReadAllText((string)GetField(service, "_settingsFilePath")!);
        var decoded = JsonSerializer.Deserialize<WindowSettings>(json, new JsonSerializerOptions
        { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
        Assert(decoded.TabDisplayMode == TabDisplayMode.Side && decoded.SelectedTabIndex == 2, "Mode and selected index serialize");
        var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Invoke(restored, "RestoreTabs"); Pump();
        Assert(restored.Tabs.Select(t => t.CurrentPath).SequenceEqual(settings.TabPaths), "Session restores tab order including duplicate paths");
        Assert(restored.SelectedTab == restored.Tabs[2], "Session restores selected duplicate by index");
        var split = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
        Invoke(split, "RestoreTabs"); Pump();
        Assert(split.SelectedLeftPaneTab == split.LeftPaneTabs[1] && split.SelectedRightPaneTab == split.RightPaneTabs[1], "Both selected tabs restore independently");
        foreach (var t in restored.Tabs.Concat(split.LeftPaneTabs).Concat(split.RightPaneTabs)) Models.Add(t.ViewModel);

        var immediate = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Invoke(immediate, "RestoreTabs");
        Assert(immediate.Tabs.Count == settings.TabPaths.Count && immediate.SelectedTab == immediate.Tabs[2],
            "Saved selection is ready before startup navigation and user actions");
        immediate.SelectedTab = immediate.Tabs[0];
        Pump();
        Assert(immediate.SelectedTab == immediate.Tabs[0], "Deferred restoration does not overwrite a newer selection");
        foreach (var t in immediate.Tabs) Models.Add(t.ViewModel);
        var earlySplit = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Invoke(earlySplit, "RestoreTabs");
        var expectedTabs = earlySplit.Tabs.ToArray();
        earlySplit.ToggleSplitPaneCommand.Execute(null); Pump();
        Assert(earlySplit.LeftPaneTabs.SequenceEqual(expectedTabs) && earlySplit.Tabs.Count == 0,
            "Splitting immediately after restore does not leave tabs in a hidden collection");
        foreach (var t in earlySplit.LeftPaneTabs.Concat(earlySplit.RightPaneTabs)) Models.Add(t.ViewModel);
    }

    private static void CheckNavigation(WindowSettingsService service, string root)
    {
        var first = Path.Combine(root, "parent", "first");
        var child = Path.Combine(first, "child");
        Directory.CreateDirectory(child);
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = (ExplorerTab)typeof(ExplorerPageViewModel).GetMethod("CreateAndRestoreTab", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(vm, new object[] { first })!;
        Models.Add(tab.ViewModel);
        Await(tab.ViewModel.TryNavigateToPathAsync(first)); Pump();
        Assert(tab.ParentPath == Path.GetDirectoryName(first), "Tooltip after initial folder navigation");
        Await(tab.ViewModel.TryNavigateToPathAsync(child)); Pump();
        Assert(tab.ParentPath == first, "Tooltip updates after folder navigation");
        tab.ViewModel.NavigateToParentCommand.Execute(null); WaitForNavigation(tab, first); Pump();
        Assert(tab.CurrentPath == first && tab.ParentPath == Path.GetDirectoryName(first), "Tooltip updates after Back");
        tab.ViewModel.NavigateForwardCommand.Execute(null); WaitForNavigation(tab, child); Pump();
        Assert(tab.CurrentPath == child && tab.ParentPath == first, "Tooltip updates after Forward");

        var startup = Path.Combine(root, "startup"); Directory.CreateDirectory(startup);
        var startupService = FakeService(Path.Combine(root, "startup-settings.json"));
        startupService.GetSettings().TabPaths = new() { first, first, child };
        startupService.GetSettings().SelectedTabIndex = 2;
        var startupVm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: startupService);
        var initialization = (Task)typeof(ExplorerPageViewModel).GetMethod("InitializeNormalModeAsync", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(startupVm, new object[] { startup })!;
        Await(initialization); Pump(); WaitForNavigation(startupVm.SelectedTab!, startup);
        Assert(startupVm.SelectedTab == startupVm.Tabs[2] && startupVm.Tabs[2].CurrentPath == startup && startupVm.Tabs[0].CurrentPath == first,
            $"Startup path opens in the restored selected tab and is not overwritten later (selected={startupVm.Tabs.IndexOf(startupVm.SelectedTab!)}, paths={string.Join(", ", startupVm.Tabs.Select(t => t.CurrentPath))})");
        foreach (var restoredTab in startupVm.Tabs) Models.Add(restoredTab.ViewModel);
    }

    private static void CheckNavigationPaneRestore(string theme)
    {
        var vm = (FastExplorer.ViewModels.Windows.MainWindowViewModel)RuntimeHelpers.GetUninitializedObject(
            typeof(FastExplorer.ViewModels.Windows.MainWindowViewModel));
        var navigation = (FrameworkElement)XamlReader.Parse(
            "<ui:NavigationView xmlns:ui=\"clr-namespace:Wpf.Ui.Controls;assembly=Wpf.Ui\" PaneDisplayMode=\"Left\" IsPaneOpen=\"False\" />");
        var groups = new List<FrameworkElement>();
        foreach (var field in new[] { "_pinnedGroup", "_drivesGroup", "_tagsGroup", "_cloudDrivesGroup" })
        {
            var item = (FrameworkElement)XamlReader.Parse(
                "<ui:NavigationViewItem xmlns:ui=\"clr-namespace:Wpf.Ui.Controls;assembly=Wpf.Ui\" Content=\"Group\" IsExpanded=\"True\" />");
            var children = (System.Collections.IList)item.GetType().GetProperty("MenuItems")!.GetValue(item)!;
            for (int i = 0; i < 8; i++) children.Add(XamlReader.Parse(
                "<ui:NavigationViewItem xmlns:ui=\"clr-namespace:Wpf.Ui.Controls;assembly=Wpf.Ui\" Content=\"Child\" />"));
            groups.Add(item);
            SetField(vm, field, item);
        }
        navigation.GetType().GetProperty("MenuItemsSource")!.SetValue(navigation, new ObservableCollection<object>(groups));
        var window = new Window { Content = navigation, Width = 600, Height = 900, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            // Initial groups are expanded even when the saved navigation state is closed.
            window.Show(); Pump(); window.UpdateLayout();
            var expandedHeight = groups[0].ActualHeight;
            vm.CollapseAllGroups(); Pump(); window.UpdateLayout();
            var collapsedHeight = groups[0].ActualHeight;
            Assert(expandedHeight > collapsedHeight + 100, $"{theme}: reproduces hidden children reserving height at closed startup");
            foreach (var group in groups)
                Assert(group.ActualHeight > 0 && group.ActualHeight <= 50, $"{theme}: restored closed navigation has compact group height");
            for (int cycle = 0; cycle < 2; cycle++)
            {
                navigation.GetType().GetProperty("IsPaneOpen")!.SetValue(navigation, true);
                vm.ExpandAllGroups(); Pump(); window.UpdateLayout();
                Assert(groups.All(g => g.ActualHeight > collapsedHeight + 100), $"{theme}: opening navigation restores children");
                navigation.GetType().GetProperty("IsPaneOpen")!.SetValue(navigation, false);
                vm.CollapseAllGroups(); Pump(); window.UpdateLayout();
                Assert(groups.All(g => Math.Abs(g.ActualHeight - collapsedHeight) < 1), $"{theme}: closing navigation removes child heights again");
            }
        }
        finally { window.Close(); Pump(); }
    }

    private static void CheckSideTabSelectionColor(Application app, ListBox list, string theme)
    {
        const string key = "AccentFillColorDefaultBrush";
        var systemAccentKey = SystemColors.AccentColorBrushKey;
        var hadResource = app.Resources.Contains(key);
        var original = app.Resources[key];
        var hadSystemAccent = app.Resources.Contains(systemAccentKey);
        var originalSystemAccent = app.Resources[systemAccentKey];
        var selected = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(list.SelectedItem);
        var selectedBorder = (Border)selected.Template.FindName("TabBorder", selected);
        var selectedIndicator = (Border)selected.Template.FindName("SelectionIndicator", selected);
        var other = Descendants<ListBoxItem>(list).First(row => row.IsVisible && !row.IsSelected);
        var otherBorder = (Border)other.Template.FindName("TabBorder", other);
        try
        {
            // Exercise the live resource replacement used by the application's color settings.
            foreach (var color in new[] { Colors.Plum, Colors.DarkSlateBlue })
            {
                var brush = new SolidColorBrush(color);
                var systemAccent = new SolidColorBrush(Color.FromRgb(color.B, color.R, color.G));
                app.Resources[key] = brush;
                app.Resources[systemAccentKey] = systemAccent;
                Pump();
                Assert(ReferenceEquals(selectedBorder.Background, brush), $"{theme}: selected side tab follows live theme color changes");
                Assert(selectedIndicator.IsVisible && ReferenceEquals(selectedIndicator.Background, systemAccent),
                    $"{theme}: the indicator follows the system accent independently of the tab background");
                Assert(!ReferenceEquals(otherBorder.Background, brush), $"{theme}: theme selection color does not affect unselected tabs");
                Assert(ReferenceEquals(selected.Foreground, app.FindResource("TextFillColorPrimaryBrush")), $"{theme}: selected title keeps theme text color");
                list.Focus(); Pump();
                Assert(ReferenceEquals(selectedBorder.Background, brush), $"{theme}: focused side tab keeps theme selection color");
                System.Windows.Input.Keyboard.ClearFocus(); Pump();
                Assert(ReferenceEquals(selectedBorder.Background, brush), $"{theme}: side tab keeps theme selection color without keyboard focus");
            }
        }
        finally
        {
            if (hadResource) app.Resources[key] = original;
            else app.Resources.Remove(key);
            if (hadSystemAccent) app.Resources[systemAccentKey] = originalSystemAccent;
            else app.Resources.Remove(systemAccentKey);
            Pump();
        }
    }

    private static void ConfigureLayoutTheme(Application app, string theme)
    {
        app.Resources.MergedDictionaries.Clear();
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            $"<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"{theme}\" />"));
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
        app.Resources.MergedDictionaries.Add(new ResourceDictionary
        {
            Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/DialogStyles.xaml")
        });
        var themeType = Type.GetType("Wpf.Ui.Appearance.ApplicationTheme, Wpf.Ui")!;
        Type.GetType("Wpf.Ui.Appearance.ApplicationThemeManager, Wpf.Ui")!.GetMethods()
            .Single(m => m.Name == "Apply" && m.GetParameters().Length == 3)
            .Invoke(null, new object[] { Enum.Parse(themeType, theme), Type.Missing, false });
    }

    private static void CheckLayout(Application app, WindowSettingsService service, string theme)
    {
        ConfigureLayoutTheme(app, theme);
        var settings = service.GetSettings();
        settings.LeftSideTabWidth = 180; settings.RightSideTabWidth = 220;
        settings.LeftSideTabVerticalOffset = 160; settings.RightSideTabVerticalOffset = 240;
        var tabs = new ObservableCollection<ExplorerTab>(Enumerable.Range(0, 30).Select(i => Tab($"Folder {i} with a very long title for trimming", service)));
        var owner = (TabControl)XamlReader.Parse(
            "<ui:TabView xmlns:ui=\"clr-namespace:Wpf.Ui.Controls;assembly=Wpf.Ui\" CanReorderTabs=\"False\" />");
        owner.ItemsSource = tabs;
        owner.DisplayMemberPath = nameof(ExplorerTab.Title);
        owner.SelectedItem = tabs[12];
        var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
        var dock = new DockPanel { LastChildFill = true, Background = (Brush)app.FindResource("ApplicationBackgroundBrush") };
        DockPanel.SetDock(strip, Dock.Left); dock.Children.Add(strip); dock.Children.Add(owner);
        var window = new Window { Width = 640, Height = 420, Content = dock, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            var header = (FrameworkElement)owner.Template.FindName("HeaderPanel", owner)!;
            var row = (FrameworkElement)VisualTreeHelper.GetParent(header);
            var content = owner.Template.FindName("PART_SelectedContentHost", owner);
            var list = (ListBox)strip.FindName("TabList");
            var scroll = Child<ScrollViewer>(list)!;
            Assert(row.Visibility == Visibility.Collapsed && strip.IsVisible, theme + " Side header and list");
            Assert(ReferenceEquals(list.ItemsSource, tabs) && ReferenceEquals(list.SelectedItem, owner.SelectedItem), "Shared items and selection");
            Assert(Math.Abs(strip.ActualWidth - 180) < 1 && scroll.ScrollableHeight > 300, "Width and isolated vertical overflow");
            Assert(Math.Abs(scroll.VerticalOffset - 160) < 1, "Startup scroll offset");
            var horizontal = (ScrollBar)strip.FindName("HorizontalBar");
            var titleViewers = Descendants<ScrollViewer>(list).Where(s => s.Name == "TitleScrollViewer").ToArray();
            Assert(horizontal.IsVisible && horizontal.Maximum > 0 && scroll.ScrollableHeight > 0, "Long names and many tabs offer horizontal and vertical scrolling together");
            var firstRow = Descendants<ListBoxItem>(list).First(item => item.IsVisible && !item.IsSelected);
            var firstTitle = Descendants<ScrollViewer>(firstRow).Single(viewer => viewer.Name == "TitleScrollViewer");
            var trimmedTitle = (TextBlock)firstTitle.Template.FindName("TrimmedTitle", firstTitle);
            Assert(trimmedTitle.IsVisible && trimmedTitle.TextTrimming == TextTrimming.CharacterEllipsis,
                "Overflowing titles show an ellipsis at the start of the horizontal range");
            CheckSideTabSelectionColor(app, list, theme);
            var close = Descendants<System.Windows.Controls.Button>(firstRow).Single();
            var selectedRow = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(list.SelectedItem);
            CheckSideCloseAppearance(selectedRow, Descendants<System.Windows.Controls.Button>(selectedRow).Single());
            Assert(!firstRow.IsTabStop && !close.IsTabStop, "Unselected tabs do not add stops to the Tab key order");
            var closePosition = close.TranslatePoint(new Point(), strip);
            horizontal.Value = horizontal.Maximum; Pump();
            Assert(titleViewers.All(s => Math.Abs(s.HorizontalOffset - s.ScrollableWidth) < 1), "Horizontal scrollbar exposes the ends of long titles");
            Assert(!trimmedTitle.IsVisible, "Scrolling the full title hides the leading ellipsis view");
            Assert(close.TranslatePoint(new Point(), strip) == closePosition && close.ActualWidth > 0, "Close buttons stay fixed while titles scroll horizontally");
            Assert(Math.Abs(scroll.VerticalOffset - 160) < 1, "Horizontal scrolling preserves vertical position");
            var wheel = new System.Windows.Input.MouseWheelEventArgs(System.Windows.Input.Mouse.PrimaryDevice, 0, -120) { RoutedEvent = UIElement.PreviewMouseWheelEvent };
            Invoke(strip, "Title_PreviewMouseWheel", titleViewers[0], wheel); Pump();
            Assert(wheel.Handled && scroll.VerticalOffset > 160, "Wheel over a title scrolls the tab list vertically");
            scroll.ScrollToVerticalOffset(160); Pump();
            foreach (var tab in tabs) tab.Title = "Short";
            Pump();
            Assert(!horizontal.IsVisible && titleViewers.All(s => s.HorizontalOffset == 0), "Short names hide the horizontal scrollbar and reset title offsets");
            foreach (var tab in tabs) tab.Title = "Folder with a very long title for horizontal scrolling";
            Pump();
            Assert(horizontal.IsVisible, "Title changes recalculate horizontal overflow");
            double narrowOverflow = horizontal.Maximum;
            strip.Width = 260; Pump();
            Assert(horizontal.Maximum < narrowOverflow && horizontal.Maximum > 0, "Widening the strip recalculates the horizontal range");
            strip.Width = 180; Pump();
            list.SelectedItem = tabs[15]; Pump();
            Assert(owner.SelectedItem == tabs[15], "Side selection forwards to owner");
            scroll.ScrollToVerticalOffset(200); Pump();
            strip.Mode = TabDisplayMode.Top; Pump();
            Assert(row.Visibility == Visibility.Visible && !strip.IsVisible && owner.SelectedItem == tabs[15], "Top preserves selection");
            Assert(ReferenceEquals(content, owner.Template.FindName("PART_SelectedContentHost", owner)), "Content host is never recreated");
            strip.Mode = TabDisplayMode.Side; Pump();
            Assert(Math.Abs(scroll.VerticalOffset - 200) < 1, "Top to Side restores scroll offset");
            list.Template = (ControlTemplate)XamlReader.Parse(
                "<ControlTemplate xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" TargetType=\"ListBox\"><ScrollViewer HorizontalScrollBarVisibility=\"Disabled\" VerticalScrollBarVisibility=\"Auto\" CanContentScroll=\"False\"><ItemsPresenter /></ScrollViewer></ControlTemplate>");
            Pump();
            scroll = Child<ScrollViewer>(list)!;
            Assert(Math.Abs(scroll.VerticalOffset - 200) < 1, "Recreating the side list template restores scroll position");
            tabs.Move(25, 1); Pump();
            Assert(list.Items[1] == tabs[1] && owner.Items[1] == tabs[1] && owner.SelectedItem == tabs[16], "Reorder shares order and selection");
            var dragged = tabs[25];
            list.ScrollIntoView(tabs[1]); Pump();
            var targetItem = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(1);
            var selected = owner.SelectedItem;
            var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic).Single(c => c.GetParameters().Length == 5);
            var drop = (DragEventArgs)constructor.Invoke(new object[]
            {
                new DataObject("FastExplorer.SideTabReorder", dragged), DragDropKeyStates.None,
                DragDropEffects.Move, targetItem, new Point(0, 0)
            });
            drop.RoutedEvent = UIElement.DropEvent;
            drop.Source = targetItem;
            Invoke(strip, "Tabs_Drop", list, drop); Pump();
            Assert(tabs[1] == dragged && owner.SelectedItem == selected && drop.Handled, "Side drop reorders original collection without changing selection");
            var beforeForeignDrop = tabs.ToArray();
            var foreignDrop = (DragEventArgs)constructor.Invoke(new object[]
            {
                new DataObject("FastExplorer.SideTabReorder", Tab("Other pane", service)), DragDropKeyStates.None,
                DragDropEffects.Move, targetItem, new Point(0, 0)
            });
            foreignDrop.RoutedEvent = UIElement.DropEvent; foreignDrop.Source = targetItem;
            Invoke(strip, "Tabs_Drop", list, foreignDrop); Pump();
            Assert(tabs.SequenceEqual(beforeForeignDrop) && owner.SelectedItem == selected, "A foreign pane drop does not remove or insert tabs");
            Invoke(strip, "Width_DragDelta", strip, new DragDeltaEventArgs(40, 0));
            Invoke(strip, "Width_DragCompleted", strip, new DragCompletedEventArgs(40, 0, false)); Pump();
            Assert(Math.Abs(settings.LeftSideTabWidth - 220) < 1, "Drag width persists");
            dock.Visibility = Visibility.Collapsed; Pump();
            settings.LeftSideTabWidth = 190;
            dock.Visibility = Visibility.Visible; Pump();
            Assert(Math.Abs(strip.Width - 190) < 1, "Pane reappearance restores width");
            settings.LeftSideTabVerticalOffset = 100000;
            strip.Mode = TabDisplayMode.Top; strip.Mode = TabDisplayMode.Side; Pump();
            Assert(Math.Abs(scroll.VerticalOffset - scroll.ScrollableHeight) < 1, "Offset clamps to current extent");
            strip.IsRightPane = true; strip.Mode = TabDisplayMode.Top; strip.Mode = TabDisplayMode.Side; Pump();
            Assert(Math.Abs(strip.Width - 220) < 1 && Math.Abs(scroll.VerticalOffset - 240) < 1, "Independent right width and offset");
            window.Width = 300; Pump();
            Assert(strip.ActualWidth <= dock.ActualWidth * .45 + 1, "Side width leaves file content visible");
            window.Width = 640; Pump();
            for (int i = tabs.Count - 1; i >= 5; i--) tabs.RemoveAt(i);
            Pump();
            Assert(scroll.VerticalOffset <= scroll.ScrollableHeight && double.IsFinite(settings.RightSideTabVerticalOffset), "Removing many tabs clamps the current scroll offset");
            Assert(Math.Abs(settings.RightSideTabVerticalOffset - scroll.VerticalOffset) < 1, "Removing tabs persists the clamped offset");
            strip.Mode = TabDisplayMode.Top; strip.Mode = TabDisplayMode.Side; Pump();
            Assert(list.Items.Count == 5 && ReferenceEquals(list.SelectedItem, owner.SelectedItem), "Mode switching after tab removal keeps selection synchronized");
            list.SelectedItem = tabs[3]; Pump();
            var bitmap = new RenderTargetBitmap((int)dock.ActualWidth, (int)dock.ActualHeight, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(dock);
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using var output = File.Create(Path.Combine(AppContext.BaseDirectory, "side-" + theme + ".png")); encoder.Save(output);
        }
        finally { window.Close(); }
    }

    private static void CheckWiring()
    {
        var source = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/Views/Pages/ExplorerPage.xaml")));
        var strips = source.Descendants().Where(e => e.Name.LocalName == "DeferredSideTabStrip").ToArray();
        Assert(strips.Length == 2, "Side strip wired in Single and shared Split content templates");
        Assert(strips.All(e => (string?)e.Attribute("Mode") == "{Binding ViewModel.TabDisplayMode}"), "All panes use the global display mode");
        Assert(strips.All(e => (string?)e.Attribute("ItemContextMenu") == "{DynamicResource TabContextMenu}"), "Existing context menu is shared");
        foreach (var lang in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "ko-KR", "zh-Hans", "hi-IN" })
        {
            var strings = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, $"../../../../../FastExplorer/Strings/{lang}/Resources.resw")));
            foreach (var key in new[] { "TabDisplay", "TopTabs", "SideTabs", "Tabs", "NewTab", "CloseTab", "LockTab", "UnlockTab" })
                Assert(strings.Descendants("data").Count(e => (string?)e.Attribute("name") == key) == 1, lang + " string " + key);
        }
    }

    private static void CheckDelayedRestoration(WindowSettingsService service)
    {
        var settings = service.GetSettings();
        settings.LeftSideTabVerticalOffset = 160;
        var tabs = new ObservableCollection<ExplorerTab>();
        var owner = new TabControl { ItemsSource = tabs };
        var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
        var dock = new DockPanel(); DockPanel.SetDock(strip, Dock.Left); dock.Children.Add(strip); dock.Children.Add(owner);
        var window = new Window { Content = dock, Width = 640, Height = 420, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            Assert(settings.LeftSideTabVerticalOffset == 160, "Empty startup view does not overwrite the saved offset before tabs restore");
            for (int i = 0; i < 30; i++) tabs.Add(Tab("Restored " + i, service));
            Pump();
            var scroll = Child<ScrollViewer>((ListBox)strip.FindName("TabList"))!;
            Assert(Math.Abs(scroll.VerticalOffset - 160) < 1, "Startup offset restores after asynchronous tab population");
        }
        finally { window.Close(); }
    }

    private static void ConfigurePageResources(Application app)
    {
        app.Resources.MergedDictionaries.Add(new ResourceDictionary
        {
            Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/ControlAnimationStyles.xaml")
        });
        app.Resources.MergedDictionaries.Add(new ResourceDictionary
        {
            Source = new Uri("pack://application:,,,/FastExplorer;component/Controls/FileDataGridTemplate.xaml")
        });
        var appSource = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/App.xaml")));
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        foreach (var element in appSource.Descendants().Where(e => e.Name.NamespaceName == "clr-namespace:FastExplorer.Helpers.Converter"))
            app.Resources[(string)element.Attribute(x + "Key")!] = Activator.CreateInstance(typeof(ExplorerTab).Assembly.GetType("FastExplorer.Helpers.Converter." + element.Name.LocalName)!)!;
    }

    private static void CheckPage(Application app, WindowSettingsService service, string theme)
    {
        ConfigurePageResources(app);
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var original = Tab("Original", service); original.ViewModel.IsHomePage = false;
        vm.TabDisplayMode = TabDisplayMode.Top;
        vm.Tabs.Add(original); vm.SelectedTab = original;
        var page = new FastExplorer.Views.Pages.ExplorerPage(vm);
        page.Background = (Brush)app.FindResource("ApplicationBackgroundBrush");
        SetField(page, "_cachedWindowSettingsService", service);
        page.Measure(new Size(1200, 600)); page.Arrange(new Rect(0, 0, 1200, 600)); page.UpdateLayout();
        var strips = Descendants<SideTabStrip>(page).ToArray();
        foreach (var strip in strips) strip.SettingsService = service;
        Assert(strips.Length == 1, "Actual ExplorerPage creates a side strip in the selected Single tab content");
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            Assert(GetField(page, "_commandBar") is null, "A hidden command bar remains unconstructed after the first page layout.");
            Assert(strips.All(strip => strip.FindName("TabList") == null), "Top tabs leave the side list unconstructed after the first layout.");
            var viewModeButton = Descendants<Button>(page).Single(button => button.Name == "ViewModeButtonNormal");
            var viewModeMenu = viewModeButton.ContextMenu;
            Assert(viewModeMenu.Items.Count == 0, "The toolbar leaves view mode choices unconstructed at startup.");
            Invoke(page, "ViewModeButton_Click", viewModeButton, new RoutedEventArgs(ButtonBase.ClickEvent)); Pump();
            Assert(ReferenceEquals(viewModeMenu.DataContext, original), "The view mode menu targets the owning tab.");
            var viewModeItem = viewModeMenu.Items.OfType<MenuItem>()
                .Single(item => Equals(item.CommandParameter, original.ViewModel.ViewMode));
            Assert(viewModeItem.IsChecked || (viewModeItem.Header is Grid menuHeader &&
                menuHeader.Children.OfType<RadioButton>().Any(radio => radio.IsChecked == true)),
                $"The view mode menu checks the owning tab's display mode ({original.ViewModel.ViewMode}).");
            viewModeMenu.IsOpen = false;
            vm.IsCommandBarVisible = true;
            var bar = GetField(page, "_commandBar");
            Assert(bar is FastExplorer.Controls.CommandBar { Visibility: Visibility.Visible },
                "Enabling the command bar constructs and binds it on demand.");
            vm.IsCommandBarVisible = false;
            vm.IsCommandBarVisible = true;
            Assert(ReferenceEquals(bar, GetField(page, "_commandBar")), "Toggling the command bar reuses the existing control.");
            vm.IsCommandBarVisible = false;
            foreach (var split in new[] { false, true })
            {
                if (vm.IsSplitPaneEnabled != split) vm.ToggleSplitPaneCommand.Execute(null);
                if (vm.SelectedRightPaneTab != null) vm.SelectedRightPaneTab.ViewModel.IsHomePage = false;
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                {
                    vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                    strips = Descendants<SideTabStrip>(page).ToArray();
                    Assert(strips.Count(s => s.IsVisible) == (mode == TabDisplayMode.Top ? 0 : split ? 2 : 1), "Actual ExplorerPage " + mode + (split ? " Split" : " Single"));
                    Assert((split ? vm.SelectedLeftPaneTab : vm.SelectedTab) == original, "Actual page mode preserves selected tab");
                    foreach (var current in strips.Where(s => s.Owner.IsVisible))
                    {
                        var grid = (Grid)current.Parent;
                        Assert(current.Owner.FocusVisualStyle == null, "Pane containers must not show a full-pane focus frame on home or folder transitions");
                        var breadcrumb = grid.Children.OfType<Border>().Single(b => Grid.GetRow(b) == 0);
                        var toolbar = grid.Children.OfType<Border>().Single(b => Grid.GetRow(b) == 1);
                        Assert(Math.Abs(breadcrumb.ActualWidth - grid.ActualWidth) < 1 && Math.Abs(toolbar.ActualWidth - grid.ActualWidth) < 1,
                            "Breadcrumb and toolbar span the pane width in both display modes");
                        if (mode == TabDisplayMode.Side)
                            Assert(Math.Abs(current.TranslatePoint(new Point(), grid).Y - grid.RowDefinitions[0].ActualHeight - grid.RowDefinitions[1].ActualHeight) < 1,
                                "Side tabs start below the breadcrumb and toolbar");
                        Assert(ReferenceEquals(current.Owner.SelectedItem, split && current.IsRightPane ? vm.SelectedRightPaneTab : split ? vm.SelectedLeftPaneTab : vm.SelectedTab),
                            "Content template side strip targets its own selected tab");
                        var tabModel = ((ExplorerTab)current.Owner.SelectedItem).ViewModel;
                        CheckListSelectionCommand(page, grid, tabModel, split && current.IsRightPane ? 2 : 0);
                        CheckCommandNavigationDoubleClick(page, grid, tabModel, split && current.IsRightPane ? 2 : 0);
                        var fileGrid = Descendants<DataGrid>(grid).Single(g => ReferenceEquals(g.DataContext, current.Owner.SelectedItem));
                        var sizeColumn = fileGrid.Columns.OfType<DataGridTemplateColumn>().Single(c => c.SortMemberPath == "Size");
                        var sizeCell = new ContentPresenter
                        {
                            Content = new FileSystemItem { Size = 1025 },
                            ContentTemplate = sizeColumn.CellTemplate
                        };
                        sizeCell.ApplyTemplate();
                        Assert(Descendants<TextBlock>(sizeCell).Single().Text == "2 KB", $"{theme}/{mode}/{split}: the size column displays rounded-up KB.");
                        foreach (var lines in new[] { (false, false), (true, false), (false, true), (true, true) })
                        {
                            service.SetGridLines(lines.Item1, lines.Item2); Pump();
                            var expected = lines switch
                            {
                                (true, true) => DataGridGridLinesVisibility.All,
                                (true, false) => DataGridGridLinesVisibility.Horizontal,
                                (false, true) => DataGridGridLinesVisibility.Vertical,
                                _ => DataGridGridLinesVisibility.None
                            };
                            Assert(fileGrid.GridLinesVisibility == expected, $"{theme}/{mode}/{split}: detail grid reacts immediately to {expected}");
                            Assert(fileGrid.HorizontalGridLinesBrush != null && fileGrid.VerticalGridLinesBrush != null,
                                "Standard grid lines resolve theme brushes");
                        }
                        service.SetGridLines(false, false);
                        var cellProxy = (FastExplorer.Helpers.BindingProxy)fileGrid.Resources["CellDensityProxy"];
                        Assert(ReferenceEquals(cellProxy.Data, tabModel), "Cell density proxy must resolve its own tab, independently of the page ViewModel");
                        var detachedCell = new DataGridCell { Style = fileGrid.CellStyle };
                        Pump();
                        Assert(detachedCell.FontSize == tabModel.ListViewFontSize && detachedCell.Padding == tabModel.FileCellPadding,
                            "Detached cells retain the actual tab's density in " + mode + "/" + split);
                        tabModel.ZoomFileList(1); Pump();
                        Assert(detachedCell.FontSize == tabModel.ListViewFontSize && detachedCell.Padding == tabModel.FileCellPadding,
                            "Detached cells follow per-tab zoom changes");
                        tabModel.ApplyDisplayDensity(tabModel.DisplayDensity); Pump();
                        var up = Descendants<System.Windows.Controls.Button>(toolbar).Single(b => b.Name.StartsWith("UpButton"));
                        var pathBar = Descendants<OverflowBreadcrumbBar>(breadcrumb).Single();
                        var currentCrumb = pathBar.Children.OfType<System.Windows.Controls.Button>().LastOrDefault(b => b.CommandParameter is string);
                        if (currentCrumb != null)
                        {
                            currentCrumb.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent)); Pump();
                            var editor = Descendants<System.Windows.Controls.TextBox>(breadcrumb).Single(t => t.Name.StartsWith("PathTextBox"));
                            Assert(editor.IsVisible && editor.Text == tabModel.CurrentPath && editor.SelectionLength == editor.Text.Length,
                                "Current breadcrumb opens the owning pane's full path editor with select-all");
                            Assert(ReferenceEquals(editor.Tag, current.Owner.SelectedItem), "Path editing captures its own tab independently of the other pane");
                            Invoke(page, "PathTextBox_KeyDown", editor, new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice,
                                PresentationSource.FromVisual(window)!, 0, System.Windows.Input.Key.Escape) { RoutedEvent = System.Windows.Input.Keyboard.KeyDownEvent }); Pump();
                            Assert(!editor.IsVisible, "Escape cancels path editing");
                        }
                        ClickButtonWithDiagnostics(Descendants<System.Windows.Controls.Button>(breadcrumb).Single(b => b.Name.StartsWith("HomeButton")), executeClick: false);
                        ClickButtonWithDiagnostics(up, executeClick: false);
                        Assert(ReferenceEquals(up.DataContext, current.Owner.SelectedItem) && ReferenceEquals(pathBar.NavigationCommand, ExplorerPage.NavigateBreadcrumbCommand),
                            "Toolbar and breadcrumb retain the selected pane's navigation target");
                        var status = grid.Children.OfType<Border>().Single(b => Grid.GetRow(b) == 3);
                        Assert(Descendants<ContentPresenter>(status).Any(p => ReferenceEquals(p.Content, tabModel)), "Status bar retains the selected pane's ViewModel");
                    }
                    if (_commandNavigationOnly) continue;
                    CheckLockPresentation(page, vm, theme, mode);
                    strips = Descendants<SideTabStrip>(page).ToArray();
                    var image = new RenderTargetBitmap((int)page.ActualWidth, (int)page.ActualHeight, 96, 96, PixelFormats.Pbgra32);
                    image.Render(page);
                    var imageEncoder = new PngBitmapEncoder(); imageEncoder.Frames.Add(BitmapFrame.Create(image));
                    using var imageOutput = File.Create(Path.Combine(AppContext.BaseDirectory, $"page-{theme}-{mode}-{(split ? "Split" : "Single")}.png"));
                    imageEncoder.Save(imageOutput);
                }
            }
            if (_commandNavigationOnly) return;
            var left = strips.Single(s => s.Owner.Name == "LeftPaneTabControl");
            var right = strips.Single(s => s.Owner.Name == "RightPaneTabControl");
            Assert(!ReferenceEquals(left.Owner.ItemsSource, right.Owner.ItemsSource), "Each side strip uses its own pane collection");
            var rightSelected = vm.SelectedRightPaneTab;
            vm.ActivePane = 0;
            var rightList = (ListBox)right.FindName("TabList");
            rightList.Focus(); Pump();
            Assert(vm.ActivePane == 2, "Keyboard focus on the right side list activates the right pane");
            ClickButtonWithDiagnostics((System.Windows.Controls.Button)right.FindName("AddTabButton")); Pump();
            Assert(vm.SelectedRightPaneTab != rightSelected && right.Owner.SelectedItem == vm.SelectedRightPaneTab, "Side plus uses the right-pane new-tab command");
            right = Descendants<SideTabStrip>(page).Single(s => s.Owner.Name == "RightPaneTabControl");
            var selectedRow = (ListBoxItem)((ListBox)right.FindName("TabList")).ItemContainerGenerator.ContainerFromItem(vm.SelectedRightPaneTab);
            ClickButtonWithDiagnostics(Descendants<System.Windows.Controls.Button>(selectedRow).Single()); Pump();
            Assert(vm.SelectedRightPaneTab == rightSelected, "Side close uses existing close command");
            Invoke(page, "TabDisplayContextMenu_Opened", left.ContextMenu, new RoutedEventArgs());
            var display = left.ContextMenu.Items.OfType<MenuItem>().Single(i => i.Name == "TabDisplayModeMenu");
            var modes = display.Items.OfType<MenuItem>().ToArray();
            Assert(modes[1].IsChecked && !modes[0].IsChecked, "Context menu indicates current mode");
            modes[0].Command.Execute(modes[0].CommandParameter); Pump();
            Assert(vm.TabDisplayMode == TabDisplayMode.Top && strips.All(s => !s.IsVisible), "Side context menu returns both panes to Top");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            strips = Descendants<SideTabStrip>(page).ToArray();
            Assert(strips.Count(s => s.IsVisible) == 1 && vm.TabDisplayMode == TabDisplayMode.Side, "Actual Side Split to Single stays Side");
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            strips = Descendants<SideTabStrip>(page).ToArray();
            Assert(strips.Count(s => s.IsVisible) == 2 && vm.TabDisplayMode == TabDisplayMode.Side, "Actual Side Single to Split stays Side");
            left = strips.Single(s => s.Owner.Name == "LeftPaneTabControl");
            var settingsVm = new SettingsViewModel(service);
            var appearance = new FastExplorer.Views.Pages.SettingsPage.FileListSettingsPage(settingsVm);
            appearance.Measure(new Size(800, 600)); appearance.Arrange(new Rect(0, 0, 800, 600)); appearance.UpdateLayout(); Pump();
            var selector = Descendants<ComboBox>(appearance).Single(c => c.Items.OfType<ComboBoxItem>().Any(i => i.Tag is TabDisplayMode));
            Assert(selector.SelectedValue is TabDisplayMode.Side, "Opening File List settings preserves the saved Side mode");
            var insertionSelector = Descendants<ComboBox>(appearance).Single(c => c.Name == "SideTabInsertionPositionComboBox");
            var previousInsertion = settingsVm.SideTabInsertionPosition;
            Assert(Equals(insertionSelector.SelectedValue, previousInsertion), "Insertion selector reads the saved preference");
            var previousOrder = vm.LeftPaneTabs.ToArray();
            insertionSelector.SelectedValue = SideTabInsertionPosition.AfterSelected; Pump();
            Assert(settingsVm.SideTabInsertionPosition == SideTabInsertionPosition.AfterSelected && vm.LeftPaneTabs.SequenceEqual(previousOrder),
                "Settings UI persists insertion preference without reordering existing tabs");
            settingsVm.SideTabInsertionPosition = SideTabInsertionPosition.End; Pump();
            Assert(Equals(insertionSelector.SelectedValue, SideTabInsertionPosition.End), "Insertion selector follows service notifications");
            settingsVm.SideTabInsertionPosition = previousInsertion; Pump();
            Invoke(page, "TabDisplayContextMenu_Opened", left.ContextMenu, new RoutedEventArgs());
            var currentModes = left.ContextMenu.Items.OfType<MenuItem>().Single(i => i.Name == "TabDisplayModeMenu").Items.OfType<MenuItem>().ToArray();
            selector.SelectedValue = TabDisplayMode.Top; Pump();
            Assert(vm.TabDisplayMode == TabDisplayMode.Top && strips.All(s => !s.IsVisible), "Appearance selector immediately changes both panes");
            Assert(currentModes[0].IsChecked && !currentModes[1].IsChecked, "An already-open tab menu updates its checkmarks when Appearance changes the mode");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            Assert(selector.SelectedValue is TabDisplayMode.Side, "Context menu mode change updates Appearance selector");
            var savedLeftTabs = vm.LeftPaneTabs.ToArray();
            var savedRightTabs = vm.RightPaneTabs.ToArray();
            var savedLeftSelection = vm.SelectedLeftPaneTab;
            var savedRightSelection = vm.SelectedRightPaneTab;
            int modeEvents = 0;
            service.TabDisplayModeChanged += (_, _) => modeEvents++;
            void CheckSynchronized(TabDisplayMode expected)
            {
                Pump();
                strips = Descendants<SideTabStrip>(page).ToArray();
                Assert(service.GetSettings().TabDisplayMode == expected && vm.TabDisplayMode == expected && settingsVm.TabDisplayMode == expected,
                    "Both setting routes share the latest value");
                Assert(Equals(selector.SelectedValue, expected), "Appearance selector follows the latest operation");
                Assert(strips.Count(s => s.IsVisible) == (expected == TabDisplayMode.Side ? 2 : 0), "Both panes follow the latest setting");
                Assert(currentModes[0].IsChecked == (expected == TabDisplayMode.Top) && currentModes[1].IsChecked == (expected == TabDisplayMode.Side),
                    "Retained menu checkmarks follow the latest operation");
                using var json = JsonDocument.Parse(File.ReadAllText((string)GetField(service, "_settingsFilePath")!),
                    new JsonDocumentOptions { AllowTrailingCommas = true });
                Assert(json.RootElement.GetProperty("TabDisplayMode").GetInt32() == (int)expected, "Latest operation is persisted");
                Assert(vm.LeftPaneTabs.SequenceEqual(savedLeftTabs) && vm.RightPaneTabs.SequenceEqual(savedRightTabs)
                    && vm.SelectedLeftPaneTab == savedLeftSelection && vm.SelectedRightPaneTab == savedRightSelection,
                    "Alternating setting routes preserve pane tabs and selections");
            }
            foreach (var expected in new[] { TabDisplayMode.Top, TabDisplayMode.Side, TabDisplayMode.Top, TabDisplayMode.Side })
            {
                Invoke(currentModes[(int)expected], "OnClick");
                CheckSynchronized(expected);
                int eventsBeforeRepeat = modeEvents;
                Invoke(currentModes[(int)expected], "OnClick");
                CheckSynchronized(expected);
                Assert(modeEvents == eventsBeforeRepeat, "Choosing the already-selected menu mode is idempotent");
                selector.SelectedValue = expected == TabDisplayMode.Top ? TabDisplayMode.Side : TabDisplayMode.Top;
                CheckSynchronized(expected == TabDisplayMode.Top ? TabDisplayMode.Side : TabDisplayMode.Top);
            }
            settingsVm.TabDisplayMode = TabDisplayMode.Side;
            currentModes[0].Command.Execute(currentModes[0].CommandParameter);
            settingsVm.TabDisplayMode = TabDisplayMode.Side;
            CheckSynchronized(TabDisplayMode.Side);
            settingsVm.TabDisplayMode = TabDisplayMode.Top;
            currentModes[1].Command.Execute(currentModes[1].CommandParameter);
            currentModes[0].Command.Execute(currentModes[0].CommandParameter);
            CheckSynchronized(TabDisplayMode.Top);
            Await(settingsVm.OnNavigatedFromAsync());
            CheckSynchronized(TabDisplayMode.Top);
            var reopenedSettings = new SettingsViewModel(service);
            var reopenedAppearance = new FastExplorer.Views.Pages.SettingsPage.FileListSettingsPage(reopenedSettings);
            reopenedAppearance.Measure(new Size(800, 600)); reopenedAppearance.Arrange(new Rect(0, 0, 800, 600)); reopenedAppearance.UpdateLayout(); Pump();
            var reopenedSelector = Descendants<ComboBox>(reopenedAppearance).Single(c => c.Items.OfType<ComboBoxItem>().Any(i => i.Tag is TabDisplayMode));
            Assert(reopenedSelector.SelectedValue is TabDisplayMode.Top, "Reopened Appearance reads the latest menu choice");
            vm.ToggleSplitPaneCommand.Execute(null);
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            var single = Descendants<SideTabStrip>(page).Single(s => s.Owner.Name == "SinglePaneTabControl");
            var singleSelected = vm.SelectedTab;
            ClickButtonWithDiagnostics((System.Windows.Controls.Button)single.FindName("AddTabButton")); Pump();
            Assert(vm.Tabs.Count == 2 && vm.SelectedTab != singleSelected, "Single Side plus selects a new tab without diagnostics");
            single = Descendants<SideTabStrip>(page).Single(s => s.Owner.Name == "SinglePaneTabControl");
            var singleRow = (ListBoxItem)((ListBox)single.FindName("TabList")).ItemContainerGenerator.ContainerFromItem(vm.SelectedTab);
            ClickButtonWithDiagnostics(Descendants<System.Windows.Controls.Button>(singleRow).Single()); Pump();
            Assert(vm.Tabs.Count == 1 && vm.SelectedTab == singleSelected, "Single Side close restores selection without diagnostics");
        }
        finally { window.Close(); }
    }

    private static IEnumerable<T> Descendants<T>(DependencyObject parent) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) yield return match;
            foreach (var nested in Descendants<T>(child)) yield return nested;
        }
    }

    private static void ClickButtonWithDiagnostics(System.Windows.Controls.Button button, bool executeClick = true)
    {
        var trace = new StringWriter();
        using var listener = new TextWriterTraceListener(trace);
        PresentationTraceSources.Refresh();
        var bindingSource = PresentationTraceSources.DataBindingSource;
        var previousLevel = bindingSource.Switch.Level;
        var parserExceptions = new List<string>();
        EventHandler<FirstChanceExceptionEventArgs> onException = (_, e) =>
        {
            if (e.Exception.GetType().Name == "TypeNameParserException") parserExceptions.Add(e.Exception.ToString());
        };
        bindingSource.Listeners.Add(listener);
        bindingSource.Switch.Level = SourceLevels.Warning;
        AppDomain.CurrentDomain.FirstChanceException += onException;
        var hoverKey = (DependencyPropertyKey)typeof(UIElement).GetField("IsMouseOverPropertyKey", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        var pressedKey = (DependencyPropertyKey)typeof(ButtonBase).GetField("IsPressedPropertyKey", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        var writeFlag = typeof(UIElement).GetMethod("WriteFlag", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var hoverFlag = Enum.Parse(writeFlag.GetParameters()[0].ParameterType, "IsMouseOverCache");
        try
        {
            var probe = new TextBlock { DataContext = new object() };
            probe.SetBinding(TextBlock.TextProperty, new Binding("MissingDiagnosticProbe"));
            Pump(); listener.Flush();
            Assert(trace.ToString().Contains("MissingDiagnosticProbe"), "Binding diagnostics listener detects path errors");
            BindingOperations.ClearBinding(probe, TextBlock.TextProperty);
            trace.GetStringBuilder().Clear();
            // Exercise the same template trigger as a mouse press, including removal during Click.
            writeFlag.Invoke(button, new[] { hoverFlag, (object)true });
            button.SetValue(hoverKey, true);
            button.SetValue(pressedKey, true);
            Pump();
            Assert(button.IsPressed && button.IsMouseOver, "Button diagnostics exercise the hovered pressed state");
            if (executeClick) Invoke(button, "OnClick");
            button.SetValue(pressedKey, false);
            writeFlag.Invoke(button, new[] { hoverFlag, (object)false });
            button.SetValue(hoverKey, false);
            Pump();
            listener.Flush();
            Assert(string.IsNullOrWhiteSpace(trace.ToString()), "Side button click binding diagnostics: " + trace);
            Assert(parserExceptions.Count == 0, "Side button click XAML parser exceptions: " + string.Join("\n", parserExceptions));
        }
        finally
        {
            AppDomain.CurrentDomain.FirstChanceException -= onException;
            bindingSource.Listeners.Remove(listener);
            bindingSource.Switch.Level = previousLevel;
        }
    }

    private static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.SystemIdle);
    private static void WaitForNavigation(ExplorerTab tab, string expectedPath)
    {
        var frame = new DispatcherFrame();
        var timeout = DateTime.UtcNow.AddSeconds(5);
        var timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(10) };
        timer.Tick += (_, _) =>
        {
            if ((tab.CurrentPath == expectedPath && !(bool)GetField(tab.ViewModel, "_isNavigating")!) || DateTime.UtcNow >= timeout)
                frame.Continue = false;
        };
        timer.Start();
        try { Dispatcher.PushFrame(frame); }
        finally { timer.Stop(); }
    }
    private static void Await(Task task)
    {
        if (!task.IsCompleted)
        {
            var frame = new DispatcherFrame();
            task.GetAwaiter().OnCompleted(() => frame.Continue = false);
            Dispatcher.PushFrame(frame);
        }
        task.GetAwaiter().GetResult();
    }
    private static void Assert(bool condition, string message) { _checks++; if (!condition) throw new Exception(message); }
    private static T FindPrivateMember<T>(object target, string name) where T : MemberInfo
    {
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.DeclaredOnly;
        for (Type? type = target.GetType(); type != null; type = type.BaseType)
            if (type.GetMember(name, flags).OfType<T>().SingleOrDefault() is { } member) return member;
        throw new MissingMemberException(target.GetType().FullName, name);
    }

    private static object? GetField(object target, string name) => FindPrivateMember<FieldInfo>(target, name).GetValue(target);
    private static void SetField(object target, string name, object? value) => FindPrivateMember<FieldInfo>(target, name).SetValue(target, value);
    private static void Invoke(object target, string name, params object[] args) => FindPrivateMember<MethodInfo>(target, name).Invoke(target, args);
    private static T? Child<T>(DependencyObject parent) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) return match;
            if (Child<T>(child) is { } found) return found;
        }
        return null;
    }
}
