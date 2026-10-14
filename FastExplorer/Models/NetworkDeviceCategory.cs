using FastExplorer.Helpers;

namespace FastExplorer.Models;

public enum NetworkDeviceCategory { Computer, Scanner, Printer, Other, Multifunction }

internal static class NetworkDeviceCategories
{
    // Windows SDK PNPX_DEVICECATEGORY_* and System.Devices.CategoryIds, never display names.
    internal static NetworkDeviceCategory Classify(IEnumerable<string> ids, bool uncServer)
    {
        var categories = ids.ToArray();
        bool Has(params string[] values) => categories.Any(id => values.Any(value =>
            id.Equals(value, StringComparison.OrdinalIgnoreCase) || id.StartsWith(value + ".", StringComparison.OrdinalIgnoreCase)));
        if (Has("MFP", "PrintFax.MFP")) return NetworkDeviceCategory.Multifunction;
        if (Has("Scanners", "Scanner", "Imaging.Scanner")) return NetworkDeviceCategory.Scanner;
        if (Has("Printers", "Printer", "PrintFax.Printer")) return NetworkDeviceCategory.Printer;
        if (uncServer || Has("Computers", "Computer", "Storage.NAS")) return NetworkDeviceCategory.Computer;
        return NetworkDeviceCategory.Other;
    }

    internal static string Label(NetworkDeviceCategory category) => LocalizationHelper.GetString("NetworkCategory" + category, category.ToString());
}
