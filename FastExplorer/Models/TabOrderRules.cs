using System.Collections.ObjectModel;

namespace FastExplorer.Models;

/// <summary>Top/Side共通のロック領域と通常領域の境界。</summary>
public static class TabOrderRules
{
    public static bool CanInsert(ObservableCollection<ExplorerTab> tabs, ExplorerTab tab, int index)
    {
        if (index < 0 || index > tabs.Count) return false;
        int lockedCount = tabs.Count(t => t.IsLocked);
        return tab.IsLocked ? index <= lockedCount : index >= lockedCount;
    }

    public static bool CanTarget(ExplorerTab tab, ExplorerTab? target) =>
        target == null || tab.IsLocked == target.IsLocked;

    /// <summary>A normal tab transferred over a locked header enters the normal region.</summary>
    public static ExplorerTab? ResolvePaneTarget(ObservableCollection<ExplorerTab> tabs, ExplorerTab tab, ExplorerTab? target) =>
        !tab.IsLocked && !tabs.Contains(tab) && target?.IsLocked == true
            ? tabs.FirstOrDefault(t => !t.IsLocked) : target;

    public static bool CanMove(ObservableCollection<ExplorerTab> tabs, ExplorerTab tab, int index) =>
        tabs.Contains(tab) && index >= 0 && index < tabs.Count && CanTarget(tab, tabs[index]);

    public static bool Move(ObservableCollection<ExplorerTab> tabs, ExplorerTab tab, int index)
    {
        int source = tabs.IndexOf(tab);
        if (!CanMove(tabs, tab, index)) return false;
        if (source != index) tabs.Move(source, index);
        return true;
    }
}
