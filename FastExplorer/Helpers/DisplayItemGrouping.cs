using FastExplorer.Models;

namespace FastExplorer.Helpers;

internal static class DisplayItemGrouping
{
    internal static int Compare(bool xDirectory, bool yDirectory, bool ascending, FolderSortMode mode)
    {
        if (xDirectory == yDirectory) return 0;
        int result = xDirectory ? -1 : 1;
        return mode == FolderSortMode.Explorer && !ascending ? -result : result;
    }
}
