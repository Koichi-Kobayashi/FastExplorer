using System.Globalization;
using System.IO;
using System.Windows.Data;
using FastExplorer.Helpers;
using FastExplorer.Services;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls;

public sealed class SideTabIconConverter : IValueConverter
{
    private static readonly HashSet<string> OneDriveRoots = new(
        new[] { "OneDrive", "OneDriveConsumer", "OneDriveCommercial" }
            .Select(Environment.GetEnvironmentVariable)
            .OfType<string>()
            .Where(Path.IsPathFullyQualified)
            .Select(Path.TrimEndingDirectorySeparator),
        StringComparer.OrdinalIgnoreCase);

    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
    {
        if (value is not string path || string.IsNullOrWhiteSpace(path))
            return SymbolRegular.Home20;
        if (path.Equals("shell:RecycleBinFolder", StringComparison.OrdinalIgnoreCase))
            return SymbolRegular.Delete20;
        if (NetworkBrowserService.IsNetworkContainer(path))
            return SymbolRegular.Globe20;
        if (path.StartsWith("tag:", StringComparison.OrdinalIgnoreCase))
            return SymbolRegular.Tag20;

        var pathSpan = path.AsSpan();
        if (pathSpan.Length == 3 && Path.IsPathFullyQualified(pathSpan) && Path.GetPathRoot(pathSpan).Length == 3)
            return SymbolRegular.HardDrive20;
        if (OneDriveRoots.Contains(Path.TrimEndingDirectorySeparator(path)))
            return SymbolRegular.Cloud20;

        return KnownFolderDisplayNames.FindResourceKey(path, KnownFolderDisplayNames.Paths) switch
        {
            "Downloads" => SymbolRegular.ArrowDownload20,
            "Desktop" => SymbolRegular.Desktop20,
            "Documents" => SymbolRegular.Document20,
            "Pictures" => SymbolRegular.Image20,
            "Music" => SymbolRegular.MusicNote220,
            "Videos" => SymbolRegular.Video20,
            _ => SymbolRegular.Folder20
        };
    }

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
        throw new NotSupportedException();
}
