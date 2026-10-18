using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Windows.Media;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Windows;

internal static class Program
{
    private static int checks;
    private static void Assert(bool condition, string message)
    {
        checks++;
        if (!condition) throw new InvalidOperationException(message);
    }

    [STAThread]
    private static int Main()
    {
        var audits = new (string Name, Action Check)[]
        {
            ("01 color picker synchronization", () => {
                var model = new ColorPickerDialogViewModel();
                var expected = Color.FromRgb(18, 52, 86);
                model.SelectedColor = expected;
                Assert(model.SelectedColor == expected, "Setting a color must not recursively replace it with intermediate RGB values.");
                model.HexColor = "#654321";
                Assert(model.Red == 101 && model.Green == 67 && model.Blue == 33, "Hex edits must update RGB fields.");
                model.Red = 12;
                Assert(model.HexColor == "#0C4321", "RGB edits must update hex text.");
            }),
            ("02 transparent color serialization", () => {
                var color = Color.FromArgb(64, 18, 52, 86);
                Assert(color.ToHex() == "#40123456", "Serializing tag colors must preserve opacity.");
                Assert(Colors.Red.ToHex() == "#FF0000", "Opaque colors retain the existing six-digit format.");
            }),
            ("03 HSV round-trip precision", () => {
                for (int r = 0; r < 256; r += 17)
                    for (int g = 0; g < 256; g += 13)
                        for (int b = 0; b < 256; b += 19) {
                            var color = Color.FromArgb(128, (byte)r, (byte)g, (byte)b);
                            var hsv = color.ToHsv();
                            Assert(ColorHelper.FromHsv(hsv.H, hsv.S, hsv.V, hsv.A) == color,
                                $"Opening and accepting HSV must preserve {color}.");
                        }
            }),
            ("04 UTC timestamps display in local time", () => {
                var utc = new DateTime(2020, 2, 3, 4, 5, 6, DateTimeKind.Utc);
                Assert(DateFormatHelper.FormatDate(utc, DateFormatType.System) ==
                    DateFormatHelper.FormatDate(utc.ToLocalTime(), DateFormatType.System), "UTC and local representations of the same instant must display identically.");
            }),
            ("05 universal date format calendar", () => {
                var previous = CultureInfo.CurrentCulture;
                try {
                    CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("th-TH");
                    Assert(DateFormatHelper.FormatDate(new DateTime(2020, 2, 3, 4, 5, 6), DateFormatType.Universal) ==
                        "2020-02-03 04:05:06", "Universal dates must use the Gregorian calendar regardless of OS culture.");
                } finally { CultureInfo.CurrentCulture = previous; }
            }),
            ("06 newtab expands virtual path variables", () => {
                const string variable = "FASTEXPLORER_BUGFIX_TARGET";
                var previous = Environment.GetEnvironmentVariable(variable);
                try {
                    Environment.SetEnvironmentVariable(variable, "shell:NetworkPlacesFolder");
                    var service = new CommandBarService(new FileSystemService((_, _) => { }));
                    string? opened = null; service.NewTabRequested += (path, _) => opened = path;
                    var result = service.ExecuteCommandAsync(service.ParseInput("newtab %" + variable + "%", 0, @"C:\", false)).GetAwaiter().GetResult();
                    Assert(result.Success && opened == NetworkBrowserService.RootPath, "newtab must expand variables before recognizing virtual paths, as cd does.");
                } finally { Environment.SetEnvironmentVariable(variable, previous); }
            }),
            ("07 forward-slash UNC navigation", () => {
                Assert(NetworkBrowserService.IsServer("//server/"), "Windows alternate separators must identify server containers.");
                Assert(NetworkBrowserService.GetParent("//server/share/folder") == @"\\server\share", "UNC parents must be canonical paths.");
                Assert(!NetworkBrowserService.IsServer("//?/C:/"), "Device paths must not become network servers.");
            }),
            ("08 network cache item isolation", () => {
                int calls = 0;
                var service = new NetworkBrowserService((_, _) => {
                    calls++;
                    return new[] { new FileSystemItem { Name = "Original", FullPath = @"\\server", Kind = FileSystemItemKind.NetworkComputer } };
                }, TimeSpan.FromSeconds(2));
                var first = service.GetItemsAsync(NetworkBrowserService.RootPath, default).GetAwaiter().GetResult();
                first[0].Name = "Changed by first tab";
                var second = service.GetItemsAsync(NetworkBrowserService.RootPath, default).GetAwaiter().GetResult();
                Assert(second[0].Name == "Original" && !ReferenceEquals(first[0], second[0]) && calls == 1,
                    "Mutating a tab's items must not mutate the shared discovery cache or other tabs.");
            }),
            ("09 column widths automatically retry failed saves", () => {
                var root = Path.Combine(Path.GetTempPath(), "FastExplorer-width-retry-" + Guid.NewGuid());
                Directory.CreateDirectory(root);
                var parent = Path.Combine(root, "blocked");
                File.WriteAllText(parent, "Temporarily unavailable directory");
                var dbPath = Path.Combine(parent, "widths.db");
                var store = new FolderColumnWidthStore(dbPath);
                try {
                    store.Set(@"C:\fixture", "Name", 321);
                    store.FlushAsync().GetAwaiter().GetResult();
                    File.Delete(parent); Directory.CreateDirectory(parent);
                    Assert(SpinWait.SpinUntil(() => File.Exists(dbPath), TimeSpan.FromSeconds(8)),
                        "A failed debounced save must retry without another user edit/read/shutdown.");
                    store.FlushAsync().GetAwaiter().GetResult();
                    Assert(store.ReadAsync(@"C:\fixture").GetAwaiter().GetResult()["Name"] == 321, "Retry must preserve the pending width.");
                } finally {
                    // SQLite pools can retain the file until cleared.
                    Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
                    Directory.Delete(root, true);
                }
            }),
            ("10 failed tag reload preserves displayed data", () => {
                var loader = new TagCollectionLoader<string>();
                ObservableCollection<string> displayed = new() { "Existing tag" };
                int publications = 0;
                void Publish(ObservableCollection<string> items) { displayed = items; publications++; }
                Assert(!loader.LoadAsync(_ => Task.FromResult<ObservableCollection<string>?>(null), Publish, default).GetAwaiter().GetResult(), "Read failure must be reported.");
                Assert(displayed.SequenceEqual(new[] { "Existing tag" }) && publications == 0, "Read failure must not erase visible tags or selections.");
                Assert(!loader.LoadAsync(_ => Task.FromException<ObservableCollection<string>?>(new IOException("injected")), Publish, default).GetAwaiter().GetResult() && publications == 0, "Thrown read failures must also preserve the collection.");
                Assert(loader.LoadAsync(_ => Task.FromResult<ObservableCollection<string>?>(new()), Publish, default).GetAwaiter().GetResult() && displayed.Count == 0, "A successful empty result must still clear deleted tags.");
            })
        };
        int failures = 0;
        foreach (var audit in audits) {
            try { audit.Check(); Console.WriteLine("PASS " + audit.Name); }
            catch (Exception ex) { failures++; Console.WriteLine("FAIL " + audit.Name + ": " + ex.Message); }
        }
        Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits; {checks} assertions; {failures} failures.");
        return failures == 0 ? 0 : 1;
    }
}
