using System.IO;
using System.Text.Json;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckLockedNavigation(string root)
    {
        string first = Path.Combine(root, "fixed"), child = Path.Combine(first, "child"), next = Path.Combine(root, "destination");
        Directory.CreateDirectory(child); Directory.CreateDirectory(next);
        foreach (var pane in new[] { "Single", "Left", "Right" })
        foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            var settings = FakeService(Path.Combine(root, $"navigation-{pane}-{mode}.json"));
            settings.SetTabDisplayMode(mode);
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: settings)
                { IsSplitPaneEnabled = pane != "Single" };
            var tabs = pane == "Single" ? vm.Tabs : pane == "Left" ? vm.LeftPaneTabs : vm.RightPaneTabs;
            var source = (ExplorerTab)typeof(ExplorerPageViewModel).GetMethod("CreateTabInternal", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
                .Invoke(vm, new object?[] { null, true })!;
            tabs.Add(source);
            Await(source.ViewModel.NavigateToDirectoryAsync(first, addToHistory: false));
            Await(source.ViewModel.NavigateToDirectoryAsync(child));
            source.IsItemsLoaded = true;
            void Select(ExplorerTab tab)
            {
                if (pane == "Single") vm.SelectedTab = tab;
                else if (pane == "Left") { vm.SelectedLeftPaneTab = tab; vm.ActivePane = 0; }
                else { vm.SelectedRightPaneTab = tab; vm.ActivePane = 2; }
            }
            ExplorerTab? Selected() => pane == "Single" ? vm.SelectedTab : pane == "Left" ? vm.SelectedLeftPaneTab : vm.SelectedRightPaneTab;
            Select(source);
            vm.LockTabCommand.Execute(source);
            var history = ((Stack<string>)GetField(source.ViewModel, "_backHistory")!).ToArray();
            var forward = (Stack<string>)GetField(source.ViewModel, "_forwardHistory")!;
            forward.Push(next); source.ViewModel.CanGoForward = true;
            foreach (var action in new[] { source.ViewModel.NavigateToParentCommand, source.ViewModel.NavigateForwardCommand,
                source.ViewModel.NavigateToParentDirectoryCommand })
            {
                Select(source); int count = tabs.Count;
                action.Execute(null);
                Await((Task)GetField(source.ViewModel, "_activeNavigationTask")!);
                Assert(tabs.Count == count + 1 && Selected() != source && !Selected()!.IsLocked, $"{pane}/{mode}: history/up opens an unlocked destination");
                Assert(!Selected()!.ViewModel.CanGoBack && !Selected()!.ViewModel.CanGoForward, "Redirected destination starts with a fresh history");
                Assert(source.CurrentPath == child && source.IsLocked && history.SequenceEqual((Stack<string>)GetField(source.ViewModel, "_backHistory")!) && forward.Peek() == next,
                    "Locked source path and both history stacks remain unchanged");
            }
            Select(source); int initial = tabs.Count;
            Await(source.ViewModel.NavigateToDirectoryAsync(child.ToUpperInvariant() + Path.DirectorySeparatorChar));
            Await(source.ViewModel.NavigateToDirectoryAsync(child, forceRefresh: true));
            Assert(tabs.Count == initial && Selected() == source, "Same Windows path and refresh do not create tabs");
            var invalid = source.ViewModel.TryNavigateToPathAsync(Path.Combine(root, "missing-folder")); Await(invalid);
            Assert(!invalid.Result && tabs.Count == initial && Selected() == source, "Invalid navigation creates no tab and retains selection");
            var firstRequest = source.ViewModel.NavigateToDirectoryAsync(next);
            var repeated = source.ViewModel.NavigateToDirectoryAsync(next);
            Await(Task.WhenAll(firstRequest, repeated));
            Assert(tabs.Count == initial + 1 && Selected()!.CurrentPath == next, "Concurrent identical requests share a destination tab");
            Assert(source.CurrentPath == child && history.SequenceEqual((Stack<string>)GetField(source.ViewModel, "_backHistory")!), "Concurrent navigation cannot alter locked path/history");
            Assert(tabs.IndexOf(Selected()!) == tabs.Where(t => t.IsLocked).Count(), "Destination is inserted at the start of the unlocked region");
            Select(source); initial = tabs.Count;
            var earlier = source.ViewModel.NavigateToDirectoryAsync(first);
            var middle = source.ViewModel.NavigateToDirectoryAsync(next);
            var latest = source.ViewModel.NavigateToDirectoryAsync(first);
            Await(Task.WhenAll(earlier, middle, latest));
            Assert(tabs.Count == initial + 1 && Selected()!.CurrentPath == first, "A/B/A concurrent navigation accepts only the newest request");
            forward.Push(child); Select(source); initial = tabs.Count;
            source.ViewModel.NavigateForwardCommand.Execute(null);
            Await((Task)GetField(source.ViewModel, "_activeNavigationTask")!);
            Assert(tabs.Count == initial && forward.Peek() == child, "Same-path history navigation neither creates a tab nor consumes locked history");
            forward.Pop();
            Select(source); initial = tabs.Count;
            source.ViewModel.NavigateToHome(); Await((Task)GetField(source.ViewModel, "_activeNavigationTask")!);
            Assert(tabs.Count == initial + 1 && Selected()!.CurrentPath == string.Empty && source.CurrentPath == child, "Home also preserves locked source");
            var unlocked = Selected()!;
            Await(unlocked.ViewModel.NavigateToDirectoryAsync(first));
            Assert(Selected() == unlocked && tabs.Count == initial + 1 && unlocked.CurrentPath == first, "Unlocked navigation keeps existing behavior");
            var groups = pane == "Right" ? vm.RightPaneTabGroups : vm.TabGroups;
            var group = new Wpf.Ui.Controls.TabGroup { Header = "Navigation group", Color = System.Windows.Media.Colors.MediumPurple, IsExpanded = false };
            groups.Add(group); source.GroupId = group.Id;
            Select(source); initial = tabs.Count;
            Await(source.ViewModel.NavigateToDirectoryAsync(next));
            Assert(tabs.Count == initial + 1 && Selected()!.GroupId == group.Id && source.GroupId == group.Id && group.IsExpanded &&
                group.Header == "Navigation group" && group.Color == System.Windows.Media.Colors.MediumPurple,
                "Locked navigation inherits existing group and reveals selection without changing name/color");
            source.GroupId = "missing-group"; Select(source);
            Await(source.ViewModel.NavigateToDirectoryAsync(first));
            Assert(Selected()!.GroupId == null, "Missing group falls back to ungrouped destination");
            Models.AddRange(tabs.Select(t => t.ViewModel));
        }
    }
}
