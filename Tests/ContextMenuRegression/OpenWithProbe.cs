using System.Reflection;
using System.IO;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Text.Json;
using FastExplorer.ShellContextMenu;

internal static class OpenWithProbe
{
    internal static void Run(string output)
    {
        var type = typeof(FilesContextMenuWrapper).Assembly.GetType("FastExplorer.Services.OpenWithSession")!;
        const BindingFlags hidden = BindingFlags.Static | BindingFlags.Instance | BindingFlags.NonPublic;
        var load = type.GetMethod("LoadAsync", hidden)!;
        var result = new List<object>();
        foreach (var extension in new[] { ".txt", ".md", ".csv" })
        {
            var legacyMethod = typeof(FilesContextMenuWrapper).GetMethod("GetAssociatedPrograms", hidden);
            var legacy = legacyMethod?.Invoke(null, new object[] { "probe" + extension }) as List<(string Name, string ExecutablePath)>;
            var lists = new List<object>();
            foreach (var recommended in new[] { false, true })
            {
                var watch = Stopwatch.StartNew();
                var task = (Task)load.Invoke(null, new object[] { "probe" + extension, CancellationToken.None, recommended })!;
                task.GetAwaiter().GetResult();
                watch.Stop();
                var session = task.GetType().GetProperty("Result")!.GetValue(task)!;
                try
                {
                    var candidates = (System.Collections.IEnumerable)type.GetProperty("Candidates", hidden)!.GetValue(session)!;
                    lists.Add(new { Filter = recommended ? "RECOMMENDED" : "NONE", ElapsedMilliseconds = watch.ElapsedMilliseconds, Candidates = candidates.Cast<object>().Select(c =>
                    {
                        var values = c.GetType().GetProperties().ToDictionary(p => p.Name, p => p.GetValue(c));
                        values["IconSystemIndex"] = Vanara.PInvoke.Shell32.Shell_GetCachedImageIndex((string)values["IconPath"]!, (int)values["IconIndex"]!, 0);
                        var iconType = type.Assembly.GetType("FastExplorer.Helpers.ShellImageList")!;
                        var image = (BitmapSource?)iconType.GetMethod("GetIcon", hidden)!.Invoke(null, new object[] { 1, values["IconSystemIndex"]!, 16 });
                        values["IconDecoded"] = image != null;
                        if (image != null)
                        {
                            var converted = new FormatConvertedBitmap(image, PixelFormats.Pbgra32, null, 0);
                            var pixels = new byte[converted.PixelWidth * converted.PixelHeight * 4];
                            converted.CopyPixels(pixels, converted.PixelWidth * 4, 0);
                            values["IconPixelHash"] = Convert.ToHexString(SHA256.HashData(pixels));
                        }
                        return values;
                    }).ToArray() });
                }
                finally { ((IAsyncDisposable)session).DisposeAsync().AsTask().GetAwaiter().GetResult(); }
            }
            result.Add(new { Extension = extension, Legacy = legacy?.Select(c => new { c.Name, c.ExecutablePath }), Shell = lists });
        }
        File.WriteAllText(output, JsonSerializer.Serialize(result, new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
        Console.WriteLine("Open With comparison saved: " + output);
    }
}
