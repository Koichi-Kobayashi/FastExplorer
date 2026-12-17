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
    private static void CheckFastGridSplitPanes(ExplorerPage page, Window window, ExplorerPageViewModel vm,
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
            SettleColumns(() => FindFastGrid(left)?.IsVisible == true && FindFastGrid(right)?.IsVisible == true &&
                Badges(left).Any(badge => badge.Opacity == 1), "Both split trials and the eligible pane badges are drawn.");
            var first = FindFastGrid(left)!;
            var second = FindFastGrid(right)!;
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
            var target = (string?)typeof(ExplorerPage).GetMethod("GetDetailsDropDestination", hiddenStatic)!
                .Invoke(null, [second, rightRows, right.ViewModel, new Point(bounds.Left + 8, bounds.Top + 8)]);
            Assert(target == destination && first.AllowDrop && second.AllowDrop, "The right name cell resolves a folder in its own pane.");
            var leftRows = Source(first);
            var dragged = left.ViewModel.SelectedItems.Single();
            var dragRow = Enumerable.Range(0, leftRows.Count).Single(i => ReferenceEquals(leftRows[i], dragged));
            var payload = (IDataObject)typeof(ExplorerPage).GetMethod("BuildDetailsDragPayload", hiddenStatic)!
                .Invoke(null, [first, left.ViewModel, leftRows, dragRow])!;
            var drop = (Task<bool>)typeof(ExplorerPage).GetMethod("DropFileItemsAsync", BindingFlags.Instance | BindingFlags.NonPublic)!
                .Invoke(page, [payload, target, DragDropKeyStates.ControlKey, DragDropEffects.Copy | DragDropEffects.Move, null])!;
            Await(drop);
            Assert(drop.GetAwaiter().GetResult() && File.Exists(dragged.FullPath) &&
                File.ReadAllText(Path.Combine(destination, dragged.Name)) == "left", "A left trial payload copies a real file to the right pane.");

            right.ViewModel.SetGroupBy("Name");
            Pump();
#if FASTDATAGRID_DETAILS
            Assert(ReferenceEquals(FindFastGrid(right), second) && ReferenceEquals(FindFastGrid(left), first) &&
                second is FastDataGrid.FastDataGrid { ItemsSource: FastDataGrid.IFastDataGridGroupedItems { GroupHeaders.Count: > 0 } },
                "Grouping updates only the affected trial grid.");
#endif
            right.ViewModel.SetGroupBy("None");
            SettleColumns(() => FindFastGrid(right)?.IsVisible == true, "Removing grouping restores only the right trial.");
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

#if FASTDATAGRID_DETAILS
            var rightGrid = (FastDataGrid.FastDataGrid)second;
            Invoke(page, "CommandBarService_SelectionRequested", "right-01?.txt", 2);
            var selectedPaths = right.ViewModel.SelectedItems.Select(item => item.FullPath).ToArray();
            var primaryPath = right.ViewModel.SelectedItem?.FullPath;
            rightGrid.ScrollToOffsets(30, 320);
            Pump();
            var rightOffset = new Point(rightGrid.HorizontalOffset, rightGrid.VerticalOffset);
            var leftBeforeRefresh = new Point(Scroll(first).HorizontalOffset, Scroll(first).VerticalOffset);
            Assert(rightOffset.X > 0 && rightOffset.Y > 0, "The right trial has a viewport to restore on both axes.");
            File.WriteAllText(Path.Combine(rightFolder, "new-on-refresh.txt"), "refresh");
            vm.ActivePane = 0;
            int leftNavigation = left.ViewModel.NavigationRequestVersion;
            int rightNavigation = right.ViewModel.NavigationRequestVersion;
            Assert(SendKey(Key.F5) && right.ViewModel.NavigationRequestVersion == rightNavigation + 1 &&
                left.ViewModel.NavigationRequestVersion == leftNavigation, "F5 starts a refresh in the focused right trial only.");
            Await(right.ViewModel.Refresh());
            SettleColumns(() => Source(second).Any(item => item.Name == "new-on-refresh.txt") &&
                right.ViewModel.SelectedItems.Select(item => item.FullPath).SequenceEqual(selectedPaths) &&
                right.ViewModel.SelectedItem?.FullPath == primaryPath &&
                new Point(rightGrid.HorizontalOffset, rightGrid.VerticalOffset) == rightOffset,
                "F5 reloads the right pane while preserving selection, primary row, and both offsets.");
            Assert(left.ViewModel.SelectedItems.Single().FullPath == dragged.FullPath &&
                new Point(Scroll(first).HorizontalOffset, Scroll(first).VerticalOffset) == leftBeforeRefresh,
                "Refreshing the right pane preserves the left selection and viewport.");

            var deleteName = "right-013.txt";
            var deletePath = Path.Combine(rightFolder, deleteName);
            var deleteRow = Source(second).Select((item, index) => (item, index))
                .Single(entry => entry.item.Name == deleteName).index;
            rightGrid.SelectedIndex = deleteRow;
            SettleColumns(() => rightGrid.IsKeyboardFocused, "The right trial has keyboard focus before Delete.");
            var fileSystem = (FileSystemService)GetField(right.ViewModel, "_fileSystemService")!;
            var previousRecycle = fileSystem.RecycleItemOverride;
            // テスト用ファイルだけを削除し、Windows のごみ箱には書き込まない。
            fileSystem.RecycleItemOverride = (path, directory) =>
            {
                if (directory || path != deletePath) throw new InvalidOperationException("Unexpected deletion target.");
                File.Delete(path);
            };
            try
            {
                ConfirmDelete(Wpf.Ui.Controls.MessageBoxButton.Close);
                Assert(File.Exists(deletePath) && right.ViewModel.SelectedItems.Single().Name == deleteName,
                    "Cancelling Delete preserves the selected file.");

                ConfirmDelete(Wpf.Ui.Controls.MessageBoxButton.Primary);
                SettleColumns(() => !File.Exists(deletePath) && Source(second).All(item => item.Name != deleteName),
                    "Confirming Delete removes the selected file from disk and the right pane.");
                Assert(rightGrid.IsKeyboardFocused && rightGrid.FocusVisualStyle == null &&
                    System.Windows.Documents.AdornerLayer.GetAdornerLayer(rightGrid)?.GetAdorners(rightGrid)?
                        .Any(adorner => adorner.GetType().Name == "FocusVisualAdorner") != true,
                    "Deleting a row keeps keyboard focus without drawing a focus border around the grid.");
                Assert(File.Exists(dragged.FullPath) && left.ViewModel.SelectedItems.Single().FullPath == dragged.FullPath,
                    "Deleting in the right pane preserves the left pane file and selection.");

                deleteName = "right-014.txt";
                deletePath = Path.Combine(rightFolder, deleteName);
                rightGrid.SelectedIndex = Source(second).Select((item, index) => (item, index))
                    .Single(entry => entry.item.Name == deleteName).index;
                ConfirmDelete(Wpf.Ui.Controls.MessageBoxButton.Primary, permanently: true);
                SettleColumns(() => !File.Exists(deletePath) && Source(second).All(item => item.Name != deleteName),
                    "Shift+Delete updates the focused right trial and permanently deletes its selected file.");
                Assert(File.Exists(dragged.FullPath) && left.ViewModel.SelectedItems.Single().FullPath == dragged.FullPath,
                    "Permanent deletion also preserves the left pane file and selection.");
            }
            finally { fileSystem.RecycleItemOverride = previousRecycle; }

            void ConfirmDelete(Wpf.Ui.Controls.MessageBoxButton response, bool permanently = false)
            {
                vm.ActivePane = 0;
                Assert(permanently ? SendShiftDelete(window) : SendKey(Key.Delete),
                    "The deletion shortcut is handled by the focused right trial.");
                bool? confirmsRightFile = null;
                // モーダル表示中にも操作できるよう、ダイアログの Dispatcher ループ内で応答する。
                var answerConfirmation = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(20) };
                answerConfirmation.Tick += (_, _) =>
                {
                    var dialog = Application.Current.Windows.OfType<Wpf.Ui.Controls.MessageBox>().FirstOrDefault(box => box.IsVisible);
                    if (dialog == null) return;
                    bool isExpected = confirmsRightFile == null && dialog.Owner == window &&
                        (dialog is FastExplorer.Helpers.PermanentDeleteConfirmation) == permanently &&
                        dialog.Content is string message && message.Contains(deleteName);
                    confirmsRightFile ??= isExpected;
                    dialog.TemplateButtonCommand.Execute(isExpected ? response : Wpf.Ui.Controls.MessageBoxButton.Close);
                };
                answerConfirmation.Start();
                try
                {
                    SettleColumns(() => confirmsRightFile != null, "Delete shows the normal folder confirmation.");
                    Await(right.ViewModel.DeleteItemsCommand.ExecutionTask!);
                }
                finally { answerConfirmation.Stop(); }
                Assert(confirmsRightFile == true, "The confirmation names the selected file and is owned by the file list window.");
                SettleColumns(() => rightGrid.IsKeyboardFocused, "Closing the confirmation restores trial keyboard focus.");
            }

            CheckFastGridColumnSettings(page, (FastDataGrid.FastDataGrid)first, rightGrid, left, right, service, destination, rightFolder);

            bool SendKey(Key key)
            {
                var input = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(second),
                    Environment.TickCount, key) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                second.RaiseEvent(input);
                return input.Handled;
            }
#endif

            vm.ToggleSplitPaneCommand.Execute(null);
            SettleColumns(() => Descendants<FrameworkElement>(page).Count(element => IsFastGrid(element) && element.IsVisible) == 1,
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

        FrameworkElement? FindFastGrid(ExplorerTab tab) => Descendants<FrameworkElement>(page)
            .SingleOrDefault(element => IsFastGrid(element) && ReferenceEquals(element.DataContext, tab));
        IEnumerable<CloudStatusImage> Badges(ExplorerTab tab) => FindFastGrid(tab)?.Parent is Grid host
            ? Descendants<CloudStatusImage>(host)
            : [];
        static bool IsFastGrid(FrameworkElement element) => AutomationProperties.GetAutomationId(element) == "FastDataGridTrial";
        static IReadOnlyList<FileSystemItem> Source(FrameworkElement trial) =>
            (IReadOnlyList<FileSystemItem>)trial.GetType().GetProperty("ItemsSource")!.GetValue(trial)!;
        static string? ColumnId(object column) => (string?)column.GetType().GetProperty("AutomationId")!.GetValue(column);
        static bool HasStatus(FrameworkElement trial) =>
            ((IList)trial.GetType().GetProperty("Columns")!.GetValue(trial)!).Cast<object>().Any(column => ColumnId(column) == "CloudStatus");
    }

#if FASTDATAGRID_DETAILS
    private static void CheckFastGridColumnSettings(ExplorerPage page, FastDataGrid.FastDataGrid leftGrid, FastDataGrid.FastDataGrid rightGrid,
        ExplorerTab left, ExplorerTab right, WindowSettingsService service, string destination, string rightFolder)
    {
        var original = service.GetDetailsColumns();
        var name = rightGrid.Columns.Single(column => column.AutomationId == "name");
        var leftName = leftGrid.Columns.Single(column => column.AutomationId == "name");
        try
        {
            var modified = rightGrid.Columns.Single(column => column.AutomationId == "modified");
            rightGrid.Columns.Move(rightGrid.Columns.IndexOf(modified), 0);
            SettleColumns(() => rightGrid.Columns[0] == name && rightGrid.Columns[1] == modified &&
                leftGrid.Columns[0] == leftName && leftGrid.Columns.First(column => column != leftName && column.AutomationId != "CloudStatus").AutomationId == "modified",
                "Moving a column keeps Name first and shares the remaining order with the other pane.");
            Assert(service.GetDetailsColumns().Single(column => column.Id == "LastModified").DisplayIndex <
                service.GetDetailsColumns().Single(column => column.Id == "Size").DisplayIndex,
                "The reordered columns are saved in the existing settings.");

            var connections = (IDictionary)GetField(page, "_fastDetailsViews")!;
            var columns = GetField(connections[rightGrid]!, "columnSettings")!;
            columns.GetType().GetMethod("OpenMenu", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(columns, null);
            var menu = (ContextMenu)columns.GetType().GetProperty("Menu", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(columns)!;
            try
            {
                var item = menu.Items.OfType<MenuItem>().Single(entry => entry.Uid == "DetailsColumn.Size");
                Assert(item.IsChecked && !menu.Items.OfType<MenuItem>().Single(entry => entry.Uid == "DetailsColumn.Name").IsEnabled,
                    "The header menu reflects visible columns and keeps Name available.");
                Invoke(item, "OnClick");
                item.IsChecked = true;
                Pump();
                Assert(!leftGrid.Columns.Any(column => column.AutomationId == "size") &&
                    !rightGrid.Columns.Any(column => column.AutomationId == "size") &&
                    !service.GetDetailsColumns().Single(column => column.Id == "Size").IsVisible,
                    "Turning off a column from the header saves and applies the choice in both panes.");
            }
            finally { menu.IsOpen = false; }

            service.FolderColumnWidths.Set(destination, "Name", 270);
            name.Width = 310;
            Assert(leftName.Width != 310 &&
                service.GetDetailsColumns().Single(column => column.Id == "Name").Width == original.Single(column => column.Id == "Name").Width,
                "Resizing a folder column keeps the other pane and global width independent.");
            Await(right.ViewModel.TryNavigateToPathAsync(destination));
            SettleColumns(() => name.Width == 270, "The destination loads its existing saved width.");
            Await(right.ViewModel.TryNavigateToPathAsync(rightFolder));
            SettleColumns(() => name.Width == 310, "Returning restores the edited folder width.");
            Await(service.FlushFolderColumnWidthsAsync());
            var reopened = new WindowSettingsService((string)GetField(service, "_settingsFilePath")!);
            var restoredColumns = reopened.GetDetailsColumns();
            Assert(!restoredColumns.Single(column => column.Id == "Size").IsVisible &&
                restoredColumns.Single(column => column.Id == "LastModified").DisplayIndex <
                restoredColumns.Single(column => column.Id == "Size").DisplayIndex,
                "A new settings service reads the shared visibility and order.");
            var restored = reopened.FolderColumnWidths.ReadAsync(rightFolder);
            Await(restored);
            Assert(restored.Result["Name"] == 310 && left.ViewModel.CurrentPath != right.ViewModel.CurrentPath,
                "A new settings service reads the saved width and the panes retain their own folders.");
        }
        finally { service.SetDetailsColumns(original); }
    }
#endif
}
