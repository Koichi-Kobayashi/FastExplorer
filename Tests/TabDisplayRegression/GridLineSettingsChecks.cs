using System.IO;
using System.Text.Json;
using System.Windows.Controls;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckGridLineSettings(string root)
    {
        var settings = FakeService(Path.Combine(root, "grid-lines.json"));
        settings.SaveSettings(settings.GetSettings());
        var first = new ExplorerViewModel(new FileSystemService(), windowSettingsService: settings);
        var dormant = new ExplorerViewModel(new FileSystemService(), windowSettingsService: settings);
        Models.Add(first); Models.Add(dormant);
        foreach (var pair in new[] { (false, false), (true, false), (false, true), (true, true) })
        {
            settings.SetGridLines(pair.Item1, pair.Item2);
            var expected = pair switch
            {
                (true, true) => DataGridGridLinesVisibility.All,
                (true, false) => DataGridGridLinesVisibility.Horizontal,
                (false, true) => DataGridGridLinesVisibility.Vertical,
                _ => DataGridGridLinesVisibility.None
            };
            Assert(first.DetailsGridLinesVisibility == expected && dormant.DetailsGridLinesVisibility == expected,
                "All tab models share grid line settings, including dormant tabs");
            var restored = JsonSerializer.Deserialize<WindowSettings>(File.ReadAllText((string)GetField(settings, "_settingsFilePath")!),
                new JsonSerializerOptions { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
            Assert(restored.ShowHorizontalGridLines == pair.Item1 && restored.ShowVerticalGridLines == pair.Item2,
                "Grid line combinations persist independently");
        }
        var legacy = JsonSerializer.Deserialize<WindowSettings>("{}")!;
        Assert(!legacy.ShowHorizontalGridLines && !legacy.ShowVerticalGridLines, "Missing grid line settings preserve legacy appearance");
    }
}
