using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckTrialInteractions(ExplorerPage page, Window window, ExplorerTab tab,
        string folder, FrameworkElement trial, ListCollectionView view)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var dispatchClick = typeof(ExplorerPage).GetMethod("OpenTrialHitAsync", hidden)!;
        var type = trial.GetType();
        var selectedIndex = type.GetProperty("SelectedIndex")!;
        var selectedItem = type.GetProperty("SelectedItem")!;
        var source = (IReadOnlyList<FileSystemItem>)type.GetProperty("ItemsSource")!.GetValue(trial)!;
        var file = source.First(item => item.Name == "item65.txt");
        string oldPath = file.FullPath, newPath = Path.Combine(folder, "renamed65.txt");
        var viewer = Descendants<ScrollViewer>(trial).First();
        window.Width = 1350;
        window.Activate();
        window.UpdateLayout();
        Pump();

        selectedIndex.SetValue(trial, view.IndexOf(file));
        var editor = StartEdit("item65");
        var top = Canvas.GetTop(editor);
        viewer.ScrollToVerticalOffset(viewer.VerticalOffset + 4);
        window.UpdateLayout();
        Pump();
        Assert(ReferenceEquals(Editor(), editor) && Canvas.GetTop(editor) < top,
            "The editor follows its name cell when scrolling.");
        editor.Text = "cancelled.txt";
        editor.RaiseEvent(new TextCompositionEventArgs(Keyboard.PrimaryDevice,
            new TextComposition(InputManager.Current, editor, ""))
            { RoutedEvent = TextCompositionManager.PreviewTextInputStartEvent });
        Press(editor, Key.Enter);
        Assert(ReferenceEquals(Editor(), editor) && File.Exists(oldPath),
            "A simulated IME composition Enter leaves the editor open.");
        Press(editor, Key.Escape);
        Assert(ReferenceEquals(Editor(), editor), "The first Escape belongs to IME composition.");
        Assert(Press(editor, Key.Escape) && Editor() is null && File.Exists(oldPath) &&
            !File.Exists(Path.Combine(folder, "cancelled.txt")), "Escape cancels without changing the file.");

        editor = StartEdit("item65");
        editor.Text = Path.GetFileName(newPath);
        Assert(Press(editor, Key.Enter) && Editor() is null, "Enter closes the editor and starts a rename.");
        var elapsed = Stopwatch.StartNew();
        while ((file.FullPath != newPath || !File.Exists(newPath)) && elapsed.Elapsed < TimeSpan.FromSeconds(8))
        {
            Pump();
            Thread.Sleep(10);
        }
        Assert(file.FullPath == newPath && File.Exists(newPath) && !File.Exists(oldPath),
            "The existing rename operation updates the actual file and its view model.");
        Assert(trial.IsKeyboardFocused && ReferenceEquals(selectedItem.GetValue(trial), file),
            "The renamed item retains selection and list focus after reordering.");

        type.GetMethod("ScrollToOffsets")!.Invoke(trial, [0d, 0d]);
        Pump();
        var body = type.GetMethod("IsBodyPoint")!;
        var hit = type.GetMethod("HitTestCell")!;
        var right = Enumerable.Range(0, (int)trial.ActualWidth).Select(x => new Point(x, 36))
            .First(point => (bool)body.Invoke(trial, [point])! && hit.Invoke(trial, [point]) is null);
        Assert(Click(new Point(right.X, 10)) is null && Click(new Point(-1, right.Y)) is null,
            "A header gutter and a point outside the body do not navigate.");
        Assert(ReferenceEquals(selectedItem.GetValue(trial), file),
            "A file is selected before opening the parent from the gutter.");
        var parent = Click(right);
        Assert(parent is not null, "A double click in the right-side body gutter dispatches navigation.");
        Await(parent!);
        Pump();
        Assert(tab.ViewModel.CurrentPath == Path.GetDirectoryName(folder),
            "The right gutter opens the parent folder even while a file is selected.");

        Await(tab.ViewModel.TryNavigateToPathAsync(Path.Combine(folder, "subfolder")));
        Pump();
        var below = Click(new Point(20, 50));
        Assert(below is not null, "A double click below the last row dispatches navigation.");
        Await(below!);
        Pump();
        Assert(tab.ViewModel.CurrentPath == folder, "The empty body opens its parent folder.");

        var active = ActiveTrial();
        var bounds = type.GetMethod("GetVisibleCellBounds")!;
        var columns = type.GetProperty("Columns")!.GetValue(active)!;
        var move = columns.GetType().GetMethod("Move")!;
        Task? fromRight;
        move.Invoke(columns, [0, 1]);
        try
        {
            Pump();
            Assert(Click(Cell(active, 0, 0), active) is null, "A column moved to the left of the name is not a parent target.");
            fromRight = Click(Cell(active, 0, 2), active);
            Assert(fromRight is not null, "A populated cell to the right of the moved name targets the parent.");
        }
        finally { move.Invoke(columns, [1, 0]); }
        Await(fromRight!);
        Pump();
        Assert(tab.ViewModel.CurrentPath == Path.GetDirectoryName(folder), "A right-side data cell opens the parent folder.");

        Await(tab.ViewModel.TryNavigateToPathAsync(folder));
        Pump();
        active = ActiveTrial();
        var folderRow = view.IndexOf(source.First(item => item.IsDirectory && item.Name == "subfolder"));
        var enter = Click(Cell(active, folderRow, 0), active);
        Assert(enter is not null, "The name cell still dispatches opening the folder.");
        Await(enter!);
        Pump();
        Assert(tab.ViewModel.CurrentPath == Path.Combine(folder, "subfolder"), "The name cell opens the clicked folder.");
        Await(tab.ViewModel.TryNavigateToPathAsync(folder));
        Pump();

        var created = tab.ViewModel.CreateNewFolderAsync();
        Await(created);
        var createdPath = created.GetAwaiter().GetResult();
        SettleColumns(() => Editor()?.IsKeyboardFocused == true, "Creating a folder starts inline rename in the trial.");
        Assert(createdPath is not null && Directory.Exists(createdPath) && Editor()?.Text == Path.GetFileName(createdPath) &&
            tab.ViewModel.SelectedItem?.FullPath == createdPath, "Creation selects the published folder and edits its name.");
        Assert(Press(Editor()!, Key.Escape) && Editor() is null, "Escape closes the automatically opened editor.");

        var delayedPath = Path.Combine(folder, "shell-created-fixture");
        Invoke(page, "StartRenameForNewItem", delayedPath, null!, null!, tab);
        Assert(Editor() is null, "Shell creation does not edit a row before it is published.");
        Directory.CreateDirectory(delayedPath);
        Await(tab.ViewModel.Refresh());
        SettleColumns(() => Editor()?.Text == Path.GetFileName(delayedPath),
            "The trial opens the editor when a Shell-created row reaches the view.");
        Assert(Press(Editor()!, Key.Escape) && Editor() is null, "The delayed editor can be cancelled.");

        FrameworkElement ActiveTrial() => Descendants<FrameworkElement>(page).Single(element =>
            element.IsVisible && AutomationProperties.GetAutomationId(element) == "FastDataGridTrial");

        Point Cell(FrameworkElement target, int row, int column)
        {
            var rect = (Rect)bounds.Invoke(target, [row, column])!;
            Assert(!rect.IsEmpty, "The test cell is visible.");
            return new Point(rect.Left + 8, rect.Top + 8);
        }

        Task? Click(Point position, FrameworkElement? target = null)
        {
            target ??= trial;
            return (Task?)dispatchClick.Invoke(page, [target, tab, type.GetProperty("ItemsSource")!.GetValue(target), position]);
        }
        TextBox? Editor() => Descendants<TextBox>(page)
            .SingleOrDefault(box => AutomationProperties.GetAutomationId(box) == "FastDataGridTrialRename");

        TextBox StartEdit(string expectedStem)
        {
            trial.Focus();
            Keyboard.Focus(trial);
            Assert(Press(trial, Key.F2), "F2 is handled by the trial grid.");
            var input = Editor() ?? throw new Exception("F2 did not create the trial name editor.");
            Assert(input.IsKeyboardFocused && input.SelectedText == expectedStem,
                "The name editor is focused and selects the base name without its extension.");
            return input;
        }

        bool Press(UIElement element, Key key)
        {
            var args = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, key)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            element.RaiseEvent(args);
            Pump();
            return args.Handled;
        }
    }
}
