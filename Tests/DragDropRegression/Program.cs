using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Diagnostics;
using FastExplorer.Models;
using FastExplorer.Services;
using Chappy.Wpf.Controls.Behaviors;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    [STAThread]
    private static void Main()
    {
        var app = new FastExplorer.App { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        app.InitializeComponent();
        // Drain routed-event/dispatcher work without starting the product's host.
        const BindingFlags appHandlers = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.DeclaredOnly;
        var startup = typeof(FastExplorer.App).GetMethod("OnStartup", appHandlers)!;
        app.Startup -= startup.CreateDelegate<StartupEventHandler>(app);
        var exit = typeof(FastExplorer.App).GetMethod("OnExit", appHandlers)!;
        app.Exit -= exit.CreateDelegate<ExitEventHandler>(app);
        var unhandled = typeof(FastExplorer.App).GetMethod("OnDispatcherUnhandledException", appHandlers)!;
        app.DispatcherUnhandledException -= unhandled.CreateDelegate<System.Windows.Threading.DispatcherUnhandledExceptionEventHandler>(app);
        var noOp = typeof(ExplorerPageViewModel).GetMethod("IsNoOpDrop", BindingFlags.Static | BindingFlags.NonPublic)!;
        var cases = new (string Source, string Destination, bool Expected)[]
        {
            (@"D:\Test\file.txt", @"D:\Test", true),
            (@"D:\Test\file.txt", @"d:\TEST\", true),
            (@"D:\Test\file.txt", @"D:\Test\Sub\..", true),
            (@"D:\Test\Folder\", @"D:\Test", true),
            (@"D:\Test\Folder", @"d:\test\folder\", true),
            (@"D:\file.txt", @"D:\", true),
            (@"D:\Test\file.txt", @"D:\Test\Sub", false),
            (@"D:\Test\file.txt", @"D:\Other", false),
            (@"D:\Test\file.txt", @"C:\Test", false),
            (@"\\server\share\Test\file.txt", @"\\server\share\Test\", true),
        };
        foreach (var test in cases)
        {
            Assert((bool)noOp.Invoke(null, [test.Source, test.Destination])! == test.Expected,
                $"Drop path: {test.Source} -> {test.Destination}");
        }

        // Raise real WPF routed events: an external drop must not reach a second handler.
        CheckDrop(DataFormats.FileDrop, useDelegate: true);
        CheckDrop("FileSystemItem", useDelegate: true);
        CheckDrop(DataFormats.FileDrop, useDelegate: false);
        CheckDrop("FileSystemItems", useDelegate: false);
        CheckDragSourceSelection();
        CheckDropInput();
        CheckBoxSelectionStart();
        CheckBoxSelectionCleanup();
        Console.WriteLine("PASS: 10 path cases, 4 WPF drop routing cases, drag-source preservation and drop input/effect safety.");
    }

    private static void CheckDropInput()
    {
        var type = typeof(ExplorerPageViewModel).Assembly.GetType("FastExplorer.Helpers.FileDropInput")!;
        var paths = type.GetMethod("GetPaths", BindingFlags.Static | BindingFlags.NonPublic)!;
        var effect = type.GetMethod("GetEffect", BindingFlags.Static | BindingFlags.NonPublic)!;
        var item = new FileSystemItem { FullPath = @"C:\source\selected.txt" };
        var data = new DataObject();
        data.SetData("FileSystemItem", item); data.SetData("FileSystemItems", new List<FileSystemItem> { item });
        var captured = new[] { item.FullPath }; data.SetData(DataFormats.FileDrop, captured);
        item.FullPath = @"C:\source\unselected.txt";
        var result = (List<string>)paths.Invoke(null, [data])!;
        Assert(result.SequenceEqual(new[] { @"C:\source\selected.txt" }), "Drop followed a mutable listing item instead of its drag-start paths.");
        captured[0] = @"C:\source\another.txt";
        Assert(result.SequenceEqual(new[] { @"C:\source\selected.txt" }), "Drop retained a mutable path array.");
        var legacy = new DataObject(); legacy.SetData("FileSystemItem", item);
        Assert(((List<string>)paths.Invoke(null, [legacy])!).SequenceEqual(new[] { item.FullPath }), "Legacy drag input was rejected.");
        foreach (var test in new[]
        {
            (DragDropKeyStates.None, DragDropEffects.Copy | DragDropEffects.Move, "C:", DragDropEffects.Move),
            (DragDropKeyStates.ControlKey, DragDropEffects.Copy | DragDropEffects.Move, "C:", DragDropEffects.Copy),
            (DragDropKeyStates.None, DragDropEffects.Copy, "C:", DragDropEffects.Copy),
            (DragDropKeyStates.None, DragDropEffects.Copy | DragDropEffects.Move, "D:", DragDropEffects.Copy),
            (DragDropKeyStates.ControlKey, DragDropEffects.Move, "C:", DragDropEffects.None),
            (DragDropKeyStates.None, DragDropEffects.Move, "D:", DragDropEffects.None),
            (DragDropKeyStates.None, DragDropEffects.None, "C:", DragDropEffects.None),
        })
            Assert((DragDropEffects)effect.Invoke(null, [@"C:\source\selected.txt", test.Item3 + @"\target", test.Item1, test.Item2])! == test.Item4, "Drop ignored copy intent or allowed effects: " + test);
    }

    private static void CheckDrop(string format, bool useDelegate)
    {
        var grid = new DataGrid();
        int delegates = 0, downstream = 0, completions = 0;
        DataGridDragDropBehavior.SetIsEnabled(grid, true);
        try
        {
            if (useDelegate)
                DataGridDragDropBehavior.SetDropHandler(grid, (_, _) => delegates++);
            DataGridDragDropBehavior.SetOnDropComplete(grid, () => completions++);
            grid.Drop += (_, _) => downstream++;
            var data = new DataObject();
            data.SetData(format, new[] { @"D:\Test\file.txt" });
            var args = (DragEventArgs)Activator.CreateInstance(typeof(DragEventArgs),
                BindingFlags.Instance | BindingFlags.NonPublic, null,
                [data, DragDropKeyStates.None, DragDropEffects.Move | DragDropEffects.Copy, grid, new Point()], null)!;
            args.RoutedEvent = DragDrop.DropEvent;
            grid.RaiseEvent(args);
            Assert(delegates == (useDelegate ? 1 : 0), $"Delegate count: {format}");
            Assert(downstream == (useDelegate ? 0 : 1), $"Downstream count: {format}");
            Assert(completions == (useDelegate ? 1 : 0), $"Completion count: {format}");
            Assert(args.Handled == useDelegate, $"Handled: {format}");
        }
        finally
        {
            DataGridDragDropBehavior.SetIsEnabled(grid, false);
        }
    }

    private static void CheckDragSourceSelection()
    {
        var top = new FileSystemItem { Name = "top.txt", FullPath = @"C:\test\top.txt" };
        var lower = new FileSystemItem { Name = "lower.txt", FullPath = @"C:\test\lower.txt" };
        var items = new System.Collections.ObjectModel.ObservableCollection<FileSystemItem> { top, lower };
        var grid = new DataGrid { ItemsSource = items, AutoGenerateColumns = false, CanUserAddRows = false, SelectionMode = DataGridSelectionMode.Extended };
        grid.Columns.Add(new DataGridTextColumn { Binding = new System.Windows.Data.Binding("Name"), Width = 300 });
        DataGridDragDropBehavior.SetIsEnabled(grid, true);
        using var source = new HwndSource(new HwndSourceParameters("Drag selection regression") { Width = 400, Height = 200, WindowStyle = unchecked((int)0x80000000) });
        source.RootVisual = grid; grid.Measure(new Size(400, 200)); grid.Arrange(new Rect(0, 0, 400, 200)); grid.UpdateLayout();
        var topRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(top);
        var lowerRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(lower);
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        var getState = typeof(DataGridDragDropBehavior).GetMethod("GetState", flags)!;
        var state = getState.Invoke(null, [grid])!;
        var stateType = state.GetType();
        void Set(string name, object value) => stateType.GetField(name)!.SetValue(state, value);
        object? Get(string name) => stateType.GetField(name)!.GetValue(state);
        void Down(DataGridRow row)
        {
            var args = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Source = row };
            typeof(DataGridDragDropBehavior).GetMethod("HandleMouseDown", flags)!.Invoke(null, [grid, args, new Point(10, 10)]);
        }
        void Up(DataGridRow row) => grid.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = UIElement.PreviewMouseLeftButtonUpEvent, Source = row });
        try
        {
            grid.SelectedItem = top; Down(topRow); Up(topRow);
            Assert(Get("SavedSelectedItems") == null, "A completed click retained the old drag selection.");
            // 行を押した瞬間は既定の選択処理前なので、まだ上の行が選択されている。
            Down(lowerRow);
            Assert(((IEnumerable<object>)Get("SavedSelectedItems")!).SequenceEqual(new object[] { lower }), "Pressing another row reused the upper row as drag source.");
            grid.SelectedItem = lower;
            Set("StartedOnRightEmptyArea", false); Set("MouseDownPos", new Point(0, 0));
            var move = typeof(DataGridDragDropBehavior).GetMethod("HandleMouseMove", flags)!;
            var args = new MouseEventArgs(Mouse.PrimaryDevice, 0) { RoutedEvent = UIElement.PreviewMouseMoveEvent };
            move.Invoke(null, [grid, args, MouseButtonState.Pressed, new Point(SystemParameters.MinimumHorizontalDragDistance / 2, 0)]);
            Assert(args.Handled && grid.SelectedItem == lower, "Movement below the drag threshold allowed default row selection.");
            var inserted = new FileSystemItem { Name = "added.txt", FullPath = @"C:\test\added.txt" };
            items.Insert(0, inserted);
            grid.UpdateLayout();
            Assert(grid.SelectedItem == lower && ((IEnumerable<object>)Get("SavedSelectedItems")!).SequenceEqual(new object[] { lower }), "Insertion above a pressed row changed selection or captured drag source.");
            // ドラッグ開始時に選択が変わっても、マウスダウン時のファイルをペイロードに使う。
            grid.SelectedItem = top;
            var vm = new FastExplorer.ViewModels.Pages.ExplorerViewModel(new FileSystemService((_, _) => { }));
            string[]? draggedPaths = null;
            DataGridDragDropBehavior.SetBuildPayload(grid, items =>
            {
                var payload = vm.BuildDragPayload(items)!;
                draggedPaths = (string[])payload.GetData(DataFormats.FileDrop)!;
                return null; // OLEのモーダルドラッグは起動せず、実際のペイロードまで確認する。
            });
            move.Invoke(null, [grid, new MouseEventArgs(Mouse.PrimaryDevice, 0) { RoutedEvent = UIElement.PreviewMouseMoveEvent }, MouseButtonState.Pressed, new Point(40, 0)]);
            Assert(draggedPaths!.SequenceEqual(new[] { lower.FullPath }) && grid.SelectedItem == lower, "Drop payload or restored selection referred to the upper file.");
            grid.SelectedItems.Clear(); grid.SelectedItems.Add(top); grid.SelectedItems.Add(lower);
            lowerRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(lower);
            Down(lowerRow);
            Assert(((IEnumerable<object>)Get("SavedSelectedItems")!).Count() == 2, "Starting drag on a selected row lost multi-selection.");
            Up(lowerRow);
            CheckDragStartGestures(grid, lowerRow, state, Down, Up);
            CheckRenameDragSelection(grid, lowerRow, state, Down, Up);
        }
        finally { DataGridDragDropBehavior.SetIsEnabled(grid, false); source.RootVisual = null; }
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
