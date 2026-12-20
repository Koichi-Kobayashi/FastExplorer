using System.IO;
using System.IO.Enumeration;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckSearch(string root)
    {
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }),
            windowSettingsService: new WindowSettingsService(Path.Combine(root,"search.json"), new WindowSettings()));
        try {
            model.Items.Add(new FileSystemItem { Name = "日本語1.Csv", Extension = ".Csv" });
            model.Items.Add(new FileSystemItem { Name = "名前", Extension = "..Xyz" });
            model.Items.Add(new FileSystemItem { Name = "A\u030a😀", IsDirectory = true });
            model.Items.Add(new FileSystemItem { Name = "Å.txt", Extension = ".txt" });
            foreach (var stem in new[] { "１２", "12", "😀12", "A\u030a12", "日本語02", "2", "12😀" })
                model.Items.Add(new FileSystemItem { Name = stem + ".Csv", Extension = ".Csv" });
            var patterns = from prefix in new[] { "*", "??", "??*", "*?*", "日本語", @"*\", "😀*" }
                           from number in new[] { "12", "1?", "2", "02", "１２", "?2", "0*2" }
                           from ext in new[] { ".c?v", "??.Csv", ".*", "*.csv", ".csv" }
                           select prefix + number + ext;
            foreach (var input in patterns.Concat(new[] { "　日", "　日本語　", "*.csv", "日本語?.CsV", "xyz", ".xyz", "A\u030a", "å", "😀", "　 ", "*", "?", "nonexistent", "" })) {
                var pattern = input.Trim();
                var reference = model.Items.Where(row =>
                    pattern.Contains('*') || pattern.Contains('?')
                        ? FileSystemName.MatchesSimpleExpression(pattern, row.Name, true)
                        : row.Name.Contains(pattern, StringComparison.OrdinalIgnoreCase) ||
                          row.Extension.TrimStart('.').Contains(pattern, StringComparison.OrdinalIgnoreCase));
                model.SearchText = input;
                Assert(model.FilteredItemsView!.Cast<FileSystemItem>().SequenceEqual(reference), "Search semantics " + input);
            }
        } finally { model.CleanupTabResources(); }
    }
}
