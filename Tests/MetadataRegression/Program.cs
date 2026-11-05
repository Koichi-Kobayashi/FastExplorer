using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;

internal static class Program
{
    private static int checks;
    private const BindingFlags StaticPrivate = BindingFlags.Static | BindingFlags.NonPublic;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static TextBlock Bind(FileSystemItem item, string property)
    {
        var block = new TextBlock();
        BindingOperations.SetBinding(block, TextBlock.TextProperty, new Binding(property) { Source = item });
        return block;
    }
    [STAThread]
    private static int Main()
    {
        var root = Path.Combine(Path.GetTempPath(), "FastExplorer-metadata-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        string language = LocalizationHelper.CurrentLanguageCode;
        var format = DateFormatHelper.CurrentDateFormat;
        int failures = 0;
        var audits = new (string, Action)[]
        {
            ("01 modified date binding", () => {
                DateFormatHelper.CurrentDateFormat = DateFormatType.System;
                var item = new FileSystemItem { LastModified = new DateTime(2020, 1, 1) };
                var block = Bind(item, nameof(item.FormattedDate));
                item.LastModified = new DateTime(2025, 3, 2);
                Assert(block.Text == item.FormattedDate, "Changing LastModified must refresh the bound date.");
            }),
            ("02 directory type binding", () => {
                var item = new FileSystemItem { Name = "archive.tar", Size = 100 };
                var block = Bind(item, nameof(item.DisplayName)); var size = Bind(item, nameof(item.FormattedSize));
                item.IsDirectory = true;
                Assert(block.Text == "archive.tar" && size.Text == "<DIR>", "A directory type change must refresh name and size bindings.");
            }),
            ("03 hidden attribute binding", () => {
                var item = new FileSystemItem(); var block = Bind(item, nameof(item.IsHidden));
                item.Attributes = FileAttributes.Hidden;
                Assert(block.Text == "True", "Changing Attributes must notify IsHidden.");
                item.Attributes = FileAttributes.Normal;
                Assert(block.Text == "False", "Removing Hidden must update its binding.");
            }),
            ("04 path size cache", () => {
                string one = Path.Combine(root, "one"), two = Path.Combine(root, "two");
                File.WriteAllBytes(one, new byte[3]); File.WriteAllBytes(two, new byte[9]);
                var item = new FileSystemItem { FullPath = one }; Assert(item.Size == 3, "Fixture size.");
                var block = Bind(item, nameof(item.FormattedSize)); item.FullPath = two;
                Assert(item.Size == 9 && block.Text == item.FormattedSize, "A new FullPath must discard the previous file's size cache and update bindings.");
            }),
            ("05 relative date and language cache", () => {
                DateFormatHelper.CurrentDateFormat = DateFormatType.App;
                var item = new FileSystemItem { LastModified = DateTime.Now.AddSeconds(-5) };
                string before = item.FormattedDate; Thread.Sleep(1200);
                Assert(item.FormattedDate != before, "Re-reading a relative date after time passes must not return an eternal cached value.");
                item.LastModified = new DateTime(2020, 1, 1);
                LocalizationHelper.CurrentLanguageCode = "ja-JP"; before = item.FormattedDate;
                LocalizationHelper.CurrentLanguageCode = "en-US";
                Assert(item.FormattedDate != before && item.FormattedDate == DateFormatHelper.FormatDate(item.LastModified), "The date cache must respect a language change.");
            }),
            ("06 clock rollback", () => {
                var field = typeof(DateFormatHelper).GetField("_cachedNow", StaticPrivate)!;
                var saved = field.GetValue(null);
                try {
                    field.SetValue(null, DateTime.Now.AddHours(1));
                    var now = (DateTime)typeof(DateFormatHelper).GetMethod("GetCachedNow", StaticPrivate)!.Invoke(null, null)!;
                    Assert(Math.Abs((now - DateTime.Now).TotalSeconds) < 2, "After the clock moves backward, cached future time must be discarded.");
                } finally { field.SetValue(null, saved); }
            }),
            ("07 invalid hexadecimal colors", () => {
                foreach (string input in new[] { "#GG0000", "#12ZZ56", "#FF00QQ00", "FFFFFFG0" })
                    Assert(!FastColorConverter.TryParseHexColor(input, out _), "Invalid hex digits must be rejected: " + input);
                Assert(FastColorConverter.TryParseHexColor("#12aBcD", out var color) && color == Color.FromRgb(0x12, 0xab, 0xcd), "Valid mixed-case hex must remain accepted.");
                bool rejected = false; try { FastColorConverter.ParseHexColor("#GG0000"); } catch (FormatException) { rejected = true; }
                Assert(rejected, "The throwing parser must reject invalid hex too.");
                foreach (string name in new[] { "Purple", "Orange", "DodgerBlue" })
                    Assert(FastColorConverter.TryParseHexColor(name, out var named) && named == (Color)ColorConverter.ConvertFromString(name) &&
                        FastColorConverter.ParseHexColor(name) == named, "Named colors must retain the standard converter fallback: " + name);
            }),
            ("08 null saved tab group color", () => {
                var snapshot = new TabGroupSession { Id = "audit", Header = "Saved", Color = null! };
                var group = typeof(TabGroupSession).GetMethod("Restore")!.Invoke(snapshot, null)!;
                Assert((Color)group.GetType().GetProperty("Color")!.GetValue(group)! == Colors.DodgerBlue &&
                    (string)group.GetType().GetProperty("Header")!.GetValue(group)! == "Saved", "A null JSON color must fall back without aborting tab restoration.");
            }),
            ("09 tag breadcrumb identity", () => {
                const string path = "tag:Work/Plans";
                var crumbs = (List<BreadcrumbItem>)new PathToBreadcrumbItemsConverter().Convert(path, typeof(object), null!, CultureInfo.InvariantCulture);
                Assert(crumbs.Count == 1 && crumbs[0].Path == path && crumbs[0].Name == "Work/Plans", "A slash in a tag key must not turn into filesystem breadcrumb segments.");
            }),
            ("10 size column boundaries", () => {
                var culture = CultureInfo.CurrentCulture;
                try {
                    foreach (string locale in new[] { "ja-JP", "en-US", "de-DE" }) {
                        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(locale);
                        string group = CultureInfo.CurrentCulture.NumberFormat.NumberGroupSeparator;
                        var item = new FileSystemItem { Size = 0 };
                        var cell = Bind(item, nameof(item.FormattedSize));
                        foreach (var (bytes, display) in new (long, string)[] {
                            (0, "0"), (1, "1"), (1023, "1"), (1024, "1"), (1025, "2"),
                            (10000, "10"), (19465, "20"),
                            (1048575, "1,024"), (1048576, "1,024"), (1048577, "1,025"),
                            (1073741823, "1,048,576"), (1073741824, "1,048,576"), (1073741825, "1,048,577"),
                            (5368709121, "5,242,881"), (long.MaxValue, "9,007,199,254,740,992")
                        }) {
                            item.Size = bytes;
                            Assert(cell.Text == display.Replace(",", group) + " KB" && item.Size == bytes,
                                $"Size column must round up and retain the byte count for {bytes} bytes ({locale}).");
                        }
                    }
                } finally { CultureInfo.CurrentCulture = culture; }
            }),
            ("11 dotfile display name", () => {
                foreach (string name in new[] { ".gitignore", ".env", "." })
                    Assert(new FileSystemItem { Name = name }.DisplayName == name, "A dotfile must not have an empty displayed name: " + name);
                Assert(new FileSystemItem { Name = "report.txt" }.DisplayName == "report", "Normal extension hiding must remain unchanged.");
            })
        };
        try {
            foreach (var (name, audit) in audits) {
                try { audit(); Console.WriteLine("PASS " + name); }
                catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + (ex.InnerException ?? ex).Message); }
            }
            Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits passed; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        } finally {
            LocalizationHelper.CurrentLanguageCode = language; DateFormatHelper.CurrentDateFormat = format;
            if (Path.GetDirectoryName(root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test directory.");
            Directory.Delete(root, true);
        }
    }
}
