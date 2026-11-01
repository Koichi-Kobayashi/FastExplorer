using System.Runtime.InteropServices;

namespace FastExplorer.Helpers;

/// <summary>Windowsの論理比較による表示専用のファイル名順。識別・永続化には使用しない。</summary>
internal static class DisplayFileNameComparer
{
    internal static int Compare(string? x, string? y)
    {
        int result = StrCmpLogicalW(x ?? string.Empty, y ?? string.Empty);
        // Windowsが同等とする名前だけを二次比較し、不安定なList/Array.Sortでも
        // 大文字小文字等の異なる名前の順序を再現可能にする。
        return result != 0 ? result : string.Compare(x, y, StringComparison.Ordinal);
    }

    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int StrCmpLogicalW(string x, string y);
}
