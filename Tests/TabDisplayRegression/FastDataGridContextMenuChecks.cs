using System.Diagnostics;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Models;
using FastExplorer.ShellContextMenu;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckFastGridContextMenus(ExplorerPage page, Window window, ExplorerTab tab,
        FrameworkElement trial, ListCollectionView view)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = trial.GetType();
        var showMenu = typeof(ExplorerPage).GetMethod("ShowFastDetailsContextMenu", hidden)!;
        var getBounds = type.GetMethod("GetVisibleCellBounds")!;
        var isBody = type.GetMethod("IsBodyPoint")!;
        var hitTest = type.GetMethod("HitTestCell")!;
        var source = (IReadOnlyList<FileSystemItem>)type.GetProperty("ItemsSource")!.GetValue(trial)!;
        var menuField = typeof(FilesContextMenuWrapper).GetField("_currentContextMenu",
            BindingFlags.Static | BindingFlags.NonPublic)!;
        var copyPaths = typeof(FilesContextMenuWrapper).GetProperty("CopyPathsToClipboard",
            BindingFlags.Static | BindingFlags.NonPublic)!;
        var rangeType = type.Assembly.GetType("FastDataGrid.IndexRange", throwOnError: true)!;
        var range = Activator.CreateInstance(rangeType, 1, 3)!;
        var selected = new[] { source[1], source[2] };
        type.GetMethod("ApplyMarqueeSelection", hidden)!.Invoke(trial, [range, false, false]);
        type.GetMethod("ScrollToOffsets")!.Invoke(trial, [0d, 0d]);
        window.Width = 1350;
        window.UpdateLayout();
        Pump();

        ShowRow(2, selected);
        ShowRow(4, [source[4]]);

        var details = (Rect)getBounds.Invoke(trial, [2, 1])!;
        Assert(!details.IsEmpty, "A cell to the right of Name is visible.");
        ShowBackground(new Point(details.Left + 4, details.Top + 4));
        Assert(tab.ViewModel.SelectedItems.SequenceEqual([source[4]]),
            "Right-clicking a cell to the right of Name keeps the existing selection.");

        var row = (Rect)getBounds.Invoke(trial, [0, 0])!;
        var right = Enumerable.Range(0, (int)trial.ActualWidth).Select(x => new Point(x, row.Top + 4))
            .First(point => (bool)isBody.Invoke(trial, [point])! && hitTest.Invoke(trial, [point]) is null);
        Assert(!ShowMenu(new Point(right.X, 10)) && !ShowMenu(new Point(-1, right.Y)),
            "A header or point outside the list does not open a trial file menu.");
        ShowBackground(right);
        Assert(tab.ViewModel.SelectedItems.SequenceEqual([source[4]]), "The right gutter preserves the existing selection.");

        tab.ViewModel.ShowFoldersOnly = true;
        Pump();
        try
        {
            Assert(view.Count == 1, "The test shows one row before opening the menu below it.");
            ShowBackground(new Point(20, row.Bottom + 15));
        }
        finally
        {
            tab.ViewModel.ShowFoldersOnly = false;
            Pump();
        }

        void ShowRow(int index, FileSystemItem[] expected)
        {
            var bounds = (Rect)getBounds.Invoke(trial, [index, 0])!;
            Assert(!bounds.IsEmpty, "The test row is visible.");
            Assert(ShowMenu(new(bounds.Left + 4, bounds.Top + 4)), "A Name cell dispatches the item menu.");
            Pump();
            var menu = (ContextMenu?)menuField.GetValue(null);
            Assert(menu is { IsOpen: true } && ReferenceEquals(menu.PlacementTarget, trial) &&
                menu.Items.OfType<MenuItem>().Any(item => item.Uid == "BuiltIn.CopyPath"),
                "The existing file menu opened on the trial grid.");
            Assert(tab.ViewModel.SelectedItems.SequenceEqual(expected),
                "File menu targets match the right-click selection.");
            string? copied = null;
            var originalCopy = copyPaths.GetValue(null);
            try
            {
                copyPaths.SetValue(null, (Action<string>)(text => copied = text));
                var action = menu!.Items.OfType<MenuItem>().Single(item => item.Uid == "BuiltIn.CopyPath");
                action.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, action));
                if (action.Command?.CanExecute(action.CommandParameter) == true) action.Command.Execute(action.CommandParameter);
                Assert(copied == string.Join(Environment.NewLine, expected.Select(item => item.FullPath)),
                    "The Copy Path menu action receives exactly the expected paths.");
            }
            finally
            {
                copyPaths.SetValue(null, originalCopy);
                menu!.IsOpen = false;
            }
            WaitForMenuClose();
        }

        void ShowBackground(Point position)
        {
            Assert(ShowMenu(position), "A background position dispatches the folder menu.");
            Pump();
            var menu = PresentationSource.CurrentSources.Cast<PresentationSource>()
                .Where(presentation => presentation.RootVisual is not null)
                .SelectMany(presentation => Descendants<ListViewEmptyAreaContextMenu>(presentation.RootVisual!))
                .SingleOrDefault(candidate => candidate.IsOpen && ReferenceEquals(candidate.PlacementTarget, trial));
            Assert(menu is not null, "The existing folder menu opened on the trial grid.");
            menu!.IsOpen = false;
            WaitForMenuClose();
        }

        void WaitForMenuClose()
        {
            var timer = Stopwatch.StartNew();
            while ((bool)GetField(page, "_isShowingContextMenu")! && timer.Elapsed < TimeSpan.FromSeconds(3))
            {
                Pump();
                Thread.Sleep(5);
            }
            Assert(!(bool)GetField(page, "_isShowingContextMenu")!, "Closing the menu clears the shared menu state.");
        }

        bool ShowMenu(Point point) => (bool)showMenu.Invoke(page, [trial, tab, source, point, (Action<FileSystemItem>)(_ => { })])!;
    }
}
