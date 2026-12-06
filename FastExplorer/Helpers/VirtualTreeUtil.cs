using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Media3D;

namespace FastExplorer.Helpers;

internal static class VirtualTreeUtil
{
    /// <summary>起点を含めて親方向にたどり、最初に見つかった指定型の要素を返します。</summary>
    internal static T? FindAncestor<T>(DependencyObject? current) where T : DependencyObject
    {
        while (current != null)
        {
            if (current is T target) return target;

            if (current is Visual or Visual3D)
            {
                current = VisualTreeHelper.GetParent(current);
                continue;
            }

            // Run などはビジュアル要素の親を取得できないため、コンテンツ側の親を使う。
            if (current is FrameworkContentElement { Parent: DependencyObject parent })
            {
                current = parent;
                continue;
            }

            current = LogicalTreeHelper.GetParent(current);
        }
        return null;
    }

    /// <summary>子のビジュアルツリーを深さ優先でたどり、最初に見つかった指定型の要素を返します。</summary>
    internal static T? FindDescendant<T>(DependencyObject? root) where T : DependencyObject
    {
        if (root == null) return null;

        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is T target) return target;
            var found = FindDescendant<T>(child);
            if (found != null) return found;
        }
        return null;
    }
}
