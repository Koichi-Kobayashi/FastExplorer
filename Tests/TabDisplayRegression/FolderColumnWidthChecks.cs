using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static double ColumnWidth(DataGrid grid, string id) => grid.Columns.Single(c => c.SortMemberPath == id).Width.Value;
    private static void DragColumn(DataGrid grid, string id, double width)
    {
        grid.UpdateLayout();
        var column = grid.Columns.Single(c => c.SortMemberPath == id);
        var header = Descendants<DataGridColumnHeader>(grid).First(h => h.Column == column);
        var thumb = Descendants<Thumb>(header).Single(t => t.Name == "PART_RightHeaderGripper");
        thumb.RaiseEvent(new DragStartedEventArgs(0, 0) { RoutedEvent = Thumb.DragStartedEvent });
        column.Width = width;
        grid.UpdateLayout();
        thumb.RaiseEvent(new DragCompletedEventArgs(0, 0, false) { RoutedEvent = Thumb.DragCompletedEvent });
        Pump();
    }

    private static void CheckFolderWidthStore(string root)
    {
        var file = Path.Combine(root, "store", "folder_column_widths.db");
        var store = new FolderColumnWidthStore(file);
        Dictionary<string, double> Read(string path) => store.ReadAsync(path).GetAwaiter().GetResult();
        Assert(!File.Exists(file) && Read(@"D:\Missing").Count == 0 && !File.Exists(file), "Missing database falls back without creating a file");
        foreach (var path in new[] { "", "shell:RecycleBinFolder", "tag:home", @"\\server", "relative\\folder", @"\\.\device" })
            Assert(FolderColumnWidthStore.FolderKey(path) == null, "Virtual/container path excluded: " + path);
        foreach (var pair in new[] { (@"C:\Folder\", "c:/folder"), (@"C:\", "c:/"), (@"\\server\share\folder\", @"\\SERVER\SHARE\folder"),
            (@"\\?\C:\Folder", @"c:\folder"), (@"\\?\UNC\server\share\folder", @"\\server\share\folder") })
            Assert(FolderColumnWidthStore.FolderKey(pair.Item1) == FolderColumnWidthStore.FolderKey(pair.Item2), "Path identity: " + pair.Item1);
        store.Set(@"D:\A", "Name", 300); store.Set(@"D:\B", "Name", 180);
        store.Set(@"D:\A", "Size", 120);
        foreach (var value in new[] { double.NaN, double.PositiveInfinity, -1, 0, 10001 }) store.Set(@"D:\A", "Name", value);
        store.Set(@"D:\A", "unknown", 99);
        Assert(Read(@"d:\a\")["Name"] == 300 && Read(@"D:\B")["Name"] == 180, "Distinct folders and invalid values");
        Assert(Read(@"D:\A").Count == 2 && Read(@"D:\AB").Count == 0, "Partial columns and similar names remain separate");
        var reopened = new FolderColumnWidthStore(file);
        Assert(reopened.ReadAsync(@"D:\A").Result["Size"] == 120, "Widths survive a new service instance");
        using (var db = new Microsoft.Data.Sqlite.SqliteConnection("Data Source=" + file))
        {
            db.Open(); using var command = db.CreateCommand();
            command.CommandText = "INSERT INTO folder_column_widths VALUES('D:\\INVALID','Name','NaN',1,1), ('D:\\INVALID','Size',-2,1,1), ('D:\\INVALID','CloudStatus',10001,1,1)";
            command.ExecuteNonQuery();
        }
        Assert(Read(@"D:\Invalid").Count == 0, "Malformed persisted widths are ignored per column");
        store.Set(@"D:\A", "Name", 333);
        reopened.Set(@"D:\A", "Name", 444);
        reopened.FlushAsync().GetAwaiter().GetResult(); store.FlushAsync().GetAwaiter().GetResult();
        Assert(Read(@"D:\A")["Name"] == 444, "Older delayed writer cannot overwrite a newer user edit");
        var batch = Stopwatch.StartNew();
        Parallel.For(0, 1000, i => store.Set(@"D:\Many\" + i, "Name", 100 + i));
        Assert(Read(@"D:\Many\999")["Name"] == 1099, "1000-folder batch round trip");
        Console.WriteLine($"1000-folder enqueue + SQLite flush/read: {batch.ElapsedMilliseconds} ms");
        var written = File.GetLastWriteTimeUtc(file);
        for (var i = 0; i < 1000; i++) store.Set(@"D:\Debounce", "Size", 100 + i);
        Assert(File.GetLastWriteTimeUtc(file) == written, "Drag updates stay in memory before debounce");
        store.FlushAsync().GetAwaiter().GetResult();
        Assert(Read(@"D:\Debounce")["Size"] == 1099, "Flush retains the final drag value");
        // Exercise the actual pruning query without thousands of individual transactions.
        using (var db = new Microsoft.Data.Sqlite.SqliteConnection("Data Source=" + file))
        {
            db.Open(); using var command = db.CreateCommand();
            command.CommandText = """
                WITH RECURSIVE n(i) AS (VALUES(1) UNION ALL SELECT i+1 FROM n WHERE i<=10000)
                INSERT INTO folder_column_widths SELECT 'OLD' || i, 'Name', 100, 1, 1 FROM n;
                """;
            command.ExecuteNonQuery();
        }
        store.Set(@"D:\Recent", "Name", 555); store.FlushAsync().GetAwaiter().GetResult();
        using (var db = new Microsoft.Data.Sqlite.SqliteConnection("Data Source=" + file))
        {
            db.Open(); using var command = db.CreateCommand(); command.CommandText = "SELECT COUNT(DISTINCT folder) FROM folder_column_widths";
            Assert((long)command.ExecuteScalar()! == FolderColumnWidthStore.MaximumFolders, "LRU folder cap is enforced");
        }
        Assert(Read(@"D:\Recent")["Name"] == 555, "Pruning preserves recently changed folders");
        var blocked = Path.Combine(root, "not-a-directory"); File.WriteAllText(blocked, "preserve");
        var failed = new FolderColumnWidthStore(Path.Combine(blocked, "widths.db"));
        failed.Set(@"D:\A", "Name", 123); failed.FlushAsync().GetAwaiter().GetResult();
        Assert(failed.ReadAsync(@"D:\A").Result["Name"] == 123 && File.ReadAllText(blocked) == "preserve", "IO failure preserves the memory edit and existing files");
    }

    private static void CheckFolderWidthViews(string root, string theme)
    {
        var service = FakeService(Path.Combine(root, theme, "views.json"));
        Directory.CreateDirectory(Path.Combine(root, theme));
        service.SetDetailsColumns(service.GetDetailsColumns().Select(c => c.Id == "Name" ? c with { Width = 280 } : c));
        var a = Directory.CreateDirectory(Path.Combine(root, theme, "A")).FullName;
        var b = Directory.CreateDirectory(Path.Combine(root, theme, "B")).FullName;
        var left = Tab("Width left", service); var right = Tab("Width right", service);
        foreach (var tab in new[] { left, right }) { tab.ViewModel.CurrentPath = a; tab.ViewModel.IsHomePage = false; }
        DataGrid Create(ExplorerTab tab)
        {
            var grid = new DataGrid { DataContext = tab, AutoGenerateColumns = false, ItemsSource = new[] { new { Name = "fixture" } } };
            foreach (var c in DetailsColumnSetting.Defaults()) grid.Columns.Add(new DataGridTextColumn { Header = c.Id, SortMemberPath = c.Id, Width = c.Width, MinWidth = 20 });
            DetailsColumnBehavior.SetSettingsService(grid, service); DetailsColumnBehavior.SetEnabled(grid, true);
            return grid;
        }
        var first = Create(left); var second = Create(right);
        var panel = new Grid(); panel.ColumnDefinitions.Add(new()); panel.ColumnDefinitions.Add(new());
        panel.Children.Add(first); panel.Children.Add(second); Grid.SetColumn(second, 1);
        var window = new Window { Content = panel, Width = 1200, Height = 400, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            Assert(ColumnWidth(first, "Name") == 280 && ColumnWidth(second, "Name") == 280, "Legacy width initializes both views " + theme);
            DragColumn(first, "Name", 350);
            Assert(ColumnWidth(second, "Name") == 280, "Same folder panes remain independent");
            right.ViewModel.CurrentPath = b; Pump(); DragColumn(second, "Name", 180);
            Assert(ColumnWidth(first, "Name") == 350, "Different folder panes remain independent");
            left.ViewModel.CurrentPath = b;
            SettleColumns(() => ColumnWidth(first, "Name") == 180, "Navigation restores B");
            left.ViewModel.CurrentPath = a;
            SettleColumns(() => ColumnWidth(first, "Name") == 350, "Navigation restores A");
            Assert(ColumnWidth(first, "Size") == 100, "A missing saved column uses the legacy width");
            right.ViewModel.CurrentPath = a;
            SettleColumns(() => ColumnWidth(second, "Name") == 350, "New visit sees last saved width");
            DragColumn(first, "Name", 390); DragColumn(second, "Name", 410);
            Assert(ColumnWidth(first, "Name") == 390 && ColumnWidth(second, "Name") == 410, "Latest edit does not broadcast to an already open view");
            service.SetDetailsColumns(service.GetDetailsColumns().Select(c => c.Id == "Size" ? c with { IsVisible = false } : c)); Pump();
            Assert(first.Columns.Single(c => c.SortMemberPath == "Size").Visibility == Visibility.Collapsed && ColumnWidth(first, "Name") == 390, "Shared visibility preserves local widths");
            // Destroy/recreate a DataGrid, as tab/pane/display-mode switches do.
            panel.Children.Remove(first); Pump(); first = Create(left); panel.Children.Add(first); Pump();
            Assert(ColumnWidth(first, "Name") == 390, "Recreated grid retains its tab's local width");
            window.Width = 900; first.Columns.Single(c => c.SortMemberPath == "Name").Width = 250; Pump();
            service.FlushFolderColumnWidthsAsync().GetAwaiter().GetResult();
            Assert(service.FolderColumnWidths.ReadAsync(a).Result["Name"] == 410, "Layout/programmatic changes and stale unload do not write widths");
            left.ViewModel.CurrentPath = "shell:RecycleBinFolder"; Pump();
            Assert(ColumnWidth(first, "Name") == 280, "Virtual view uses the legacy fallback");
            left.ViewModel.CurrentPath = a;
            SettleColumns(() => ColumnWidth(first, "Name") == 410, "Leaving virtual view restores folder widths");
            Assert(service.GetDetailsColumns().Single(c => c.Id == "Name").Width == 280, "Folder edits never modify the legacy width");
            Assert(new FolderColumnWidthStore(Path.Combine(root, theme, "folder_column_widths.db")).ReadAsync(a).Result["Name"] == 410, "Restart reads the final explicit user edit");
        }
        finally { window.Close(); service.FlushFolderColumnWidthsAsync().GetAwaiter().GetResult(); }
    }
}
