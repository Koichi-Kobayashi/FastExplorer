using System.Collections;
using System.ComponentModel;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckTrialSplitPanes(ExplorerPage page, Window window, ExplorerPageViewModel vm,
        ExplorerTab left, WindowSettingsService service, string root)
    {
        var leftFolder = Directory.CreateDirectory(Path.Combine(root, "split-cloud")).FullName;
        var rightFolder = Directory.CreateDirectory(Path.Combine(root, "split-local")).FullName;
        var destination = Directory.CreateDirectory(Path.Combine(rightFolder, "destination")).FullName;
        for (int i = 0; i < 64; i++)
        {
            File.WriteAllText(Path.Combine(leftFolder, $"left-{i:000}.txt"), "left");
            File.WriteAllText(Path.Combine(rightFolder, $"right-{i:000}.txt"), "right");
        }

        Task<IReadOnlyList<(string, string)>> Discover() => Task.FromResult<IReadOnlyList<(string, string)>>([("Fixture", leftFolder)]);
        var cache = new CloudStatusCache(path => CloudStatusResult.FromShell(path, 0, 19, (uint)CloudItemState.OnlineOnly));
        var leftSession = new CloudStatusSession(Discover, cache);
        var rightSession = new CloudStatusSession(Discover, cache);
        left.ViewModel.CloudStatus.Dispose();
        SetField(left.ViewModel, "_cloudStatus", leftSession);
        var right = Tab("Split local trial", service);
        SetField(right.ViewModel, "_cloudStatus", rightSession);
        right.ViewModel.ViewMode = ViewMode.Details;
        window.Width = 1500;
        vm.RightPaneTabs.Add(right);
        vm.SelectedRightPaneTab = right;
        vm.ToggleSplitPaneCommand.Execute(null);
        try
        {
            Await(left.ViewModel.TryNavigateToPathAsync(leftFolder));
            Await(right.ViewModel.TryNavigateToPathAsync(rightFolder));
            SettleColumns(() => FindTrial(left)?.IsVisible == true && FindTrial(right)?.IsVisible == true &&
                Badges(left).Any(badge => badge.Opacity == 1), "Both split trials and the eligible pane badges are drawn.");
            var first = FindTrial(left)!;
            var second = FindTrial(right)!;
            Assert(!Descendants<DataGrid>(page).Any(grid => grid.Name == "SplitFileDataGrid" && (grid.IsVisible ||
                grid.ItemsSource is not null)), "Each trial avoids displaying or attaching its standard DataGrid.");
            Assert(HasStatus(first) && leftSession.IsActive && leftSession.IsEligible &&
                !HasStatus(second) && rightSession.IsActive && !rightSession.IsEligible && !Badges(right).Any(),
                "Only the OneDrive pane shows status while both sessions remain active.");

            vm.ActivePane = 0;
            second.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, Environment.TickCount, MouseButton.Right)
                { RoutedEvent = Mouse.PreviewMouseDownEvent });
            Assert(vm.ActivePane == 2, "Input on the right trial activates the right pane.");
            var type = first.GetType();
            type.GetProperty("SelectedIndex")!.SetValue(first, 5);
            type.GetProperty("SelectedIndex")!.SetValue(second, 8);
            Assert(left.ViewModel.SelectedItems.Single().Name == "left-005.txt" &&
                right.ViewModel.SelectedItems.Single().Name == "right-007.txt", "Each pane publishes its own selection.");

            ScrollViewer Scroll(FrameworkElement trial) => (ScrollViewer)((Decorator)trial).Child;
            type.GetMethod("ScrollToOffsets")!.Invoke(first, [90d, 300d]);
            Pump();
            var leftOffset = new Point(Scroll(first).HorizontalOffset, Scroll(first).VerticalOffset);
            Assert(leftOffset.X > 0 && leftOffset.Y > 0 && Scroll(second).HorizontalOffset == 0 &&
                Scroll(second).VerticalOffset == 0, "The left pane scrolls independently on both axes.");
            type.GetMethod("ScrollToOffsets")!.Invoke(second, [30d, 200d]);
            Pump();
            Assert(Scroll(second).HorizontalOffset > 0 && Scroll(second).VerticalOffset > 0 &&
                leftOffset == new Point(Scroll(first).HorizontalOffset, Scroll(first).VerticalOffset),
                "Scrolling the right pane preserves the left viewport.");

            var rightSort = (right.ViewModel.SortColumn, right.ViewModel.SortAscending);
            var rightOrder = Source(second).Select(item => item.FullPath).ToArray();
            var rightArrow = type.GetProperty("SortIndicatorColumn")!.GetValue(second);
            var columns = (IList)type.GetProperty("Columns")!.GetValue(first)!;
            var size = columns.Cast<object>().Single(column => ColumnId(column) == "size");
            Await((Task)type.GetMethod("SortHeaderAsync", BindingFlags.NonPublic | BindingFlags.Instance)!
                .Invoke(first, [columns.IndexOf(size)])!);
            Await(left.ViewModel.PendingSort);
            Pump();
            Assert(left.ViewModel.SortColumn == "Size" &&
                ReferenceEquals(type.GetProperty("SortIndicatorColumn")!.GetValue(first), size) &&
                Equals(type.GetProperty("SortIndicatorDirection")!.GetValue(first), left.ViewModel.SortAscending
                    ? ListSortDirection.Ascending : ListSortDirection.Descending), "Only the left sort and arrow are updated.");
            Assert((right.ViewModel.SortColumn, right.ViewModel.SortAscending) == rightSort &&
                ReferenceEquals(type.GetProperty("SortIndicatorColumn")!.GetValue(second), rightArrow) &&
                Source(second).Select(item => item.FullPath).SequenceEqual(rightOrder) &&
                right.ViewModel.SelectedItems.Single().Name == "right-007.txt", "Sorting the left pane preserves the right state.");

            type.GetMethod("ScrollToOffsets")!.Invoke(second, [0d, 0d]);
            Pump();
            var rightRows = Source(second);
            var dropRow = Enumerable.Range(0, rightRows.Count).Single(i => rightRows[i].Name == "destination");
            var bounds = (Rect)type.GetMethod("GetVisibleCellBounds")!.Invoke(second, [dropRow, 0])!;
            const BindingFlags hiddenStatic = BindingFlags.NonPublic | BindingFlags.Static;
            var target = (string?)typeof(ExplorerPage).GetMethod("GetTrialDropDestination", hiddenStatic)!
                .Invoke(null, [second, rightRows, right.ViewModel, new Point(bounds.Left + 8, bounds.Top + 8)]);
            Assert(target == destination && first.AllowDrop && second.AllowDrop, "The right name cell resolves a folder in its own pane.");
            var leftRows = Source(first);
            var dragged = left.ViewModel.SelectedItems.Single();
            var dragRow = Enumerable.Range(0, leftRows.Count).Single(i => ReferenceEquals(leftRows[i], dragged));
            var payload = (IDataObject)typeof(ExplorerPage).GetMethod("BuildTrialDragPayload", hiddenStatic)!
                .Invoke(null, [first, left.ViewModel, leftRows, dragRow])!;
            var drop = (Task<bool>)typeof(ExplorerPage).GetMethod("DropFileItemsAsync", BindingFlags.Instance | BindingFlags.NonPublic)!
                .Invoke(page, [payload, target, DragDropKeyStates.ControlKey, DragDropEffects.Copy | DragDropEffects.Move, null])!;
            Await(drop);
            Assert(drop.GetAwaiter().GetResult() && File.Exists(dragged.FullPath) &&
                File.ReadAllText(Path.Combine(destination, dragged.Name)) == "left", "A left trial payload copies a real file to the right pane.");

            right.ViewModel.SetGroupBy("Name");
            Pump();
#if FASTDATAGRID_TRIAL
            Assert(ReferenceEquals(FindTrial(right), second) && ReferenceEquals(FindTrial(left), first) &&
                second is FastDataGrid.FastDataGrid { ItemsSource: FastDataGrid.IFastDataGridGroupedItems { GroupHeaders.Count: > 0 } },
                "Grouping updates only the affected trial grid.");
#endif
            right.ViewModel.SetGroupBy("None");
            SettleColumns(() => FindTrial(right)?.IsVisible == true, "Removing grouping restores only the right trial.");
            Invoke(page, "CommandBarService_SelectionRequested", "right-01?.txt", 2);
            Assert(right.ViewModel.SelectedItems.Count == 10 && left.ViewModel.SelectedItems.Single() == dragged,
                "Command-bar wildcard selection targets only the requested pane.");
            Invoke(page, "CommandBarControl_FocusPaneRequested", null!, 2);
            Pump();
            Assert(second.IsKeyboardFocused && vm.ActivePane == 2 && right.ViewModel.SelectedItems.Count == 10,
                "Command-bar focus targets the trial and preserves its selected rows.");

            Type("R", "right-000.txt");
            Type("r", "right-001.txt");
            Type("ight-01", "right-010.txt");
            Assert(left.ViewModel.SelectedItems.Single() == dragged,
                "Typing moves selection in the focused pane only.");

            vm.ToggleSplitPaneCommand.Execute(null);
            SettleColumns(() => Descendants<FrameworkElement>(page).Count(element => IsTrial(element) && element.IsVisible) == 1,
                "Exiting split mode leaves one trial grid.");
            Assert(!first.IsLoaded && !second.IsLoaded, "Split controls are detached after exiting split mode.");

            void Type(string text, string expected)
            {
                var input = new TextCompositionEventArgs(Keyboard.PrimaryDevice,
                    new TextComposition(InputManager.Current, second, text))
                    { RoutedEvent = TextCompositionManager.PreviewTextInputEvent };
                second.RaiseEvent(input);
                Pump();
                Assert(input.Handled && right.ViewModel.SelectedItems.Single().Name == expected,
                    "Typing selects the expected visible filename in natural order: " + expected);
            }
        }
        finally
        {
            right.ViewModel.CleanupTabResources();
        }

        FrameworkElement? FindTrial(ExplorerTab tab) => Descendants<FrameworkElement>(page)
            .SingleOrDefault(element => IsTrial(element) && ReferenceEquals(element.DataContext, tab));
        IEnumerable<CloudStatusImage> Badges(ExplorerTab tab) => FindTrial(tab)?.Parent is Grid host
            ? Descendants<CloudStatusImage>(host)
            : [];
        static bool IsTrial(FrameworkElement element) => AutomationProperties.GetAutomationId(element) == "FastDataGridTrial";
        static IReadOnlyList<FileSystemItem> Source(FrameworkElement trial) =>
            (IReadOnlyList<FileSystemItem>)trial.GetType().GetProperty("ItemsSource")!.GetValue(trial)!;
        static string? ColumnId(object column) => (string?)column.GetType().GetProperty("AutomationId")!.GetValue(column);
        static bool HasStatus(FrameworkElement trial) =>
            ((IList)trial.GetType().GetProperty("Columns")!.GetValue(trial)!).Cast<object>().Any(column => ColumnId(column) == "CloudStatus");
    }
}
