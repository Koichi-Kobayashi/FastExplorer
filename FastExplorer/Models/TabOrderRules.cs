using System.Collections.ObjectModel;

namespace FastExplorer.Models;

/// <summary>Top/Side共通のロック領域と通常領域の境界。</summary>
public static class TabOrderRules
{
    public static bool CanInsert(ObservableCollection<ExplorerTab> tabs, ExplorerTab tab, int index)
    {
        if (index < 0 || index > tabs.Count) return false;
        var members = tabs.Where(t => t.GroupId == tab.GroupId).ToArray();
        int lockedEnd = members.Where(t => t.IsLocked).Select(t => tabs.IndexOf(t) + 1).DefaultIfEmpty(
            !tab.IsLocked ? 0 : members.Length == 0 ? index : tabs.IndexOf(members[0])).Max();
        return tab.IsLocked ? index <= lockedEnd : index >= lockedEnd;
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

    /// <summary>Keep the native first-occurrence group order and put locked tabs first within each section.</summary>
    public static void NormalizeLocks(ObservableCollection<ExplorerTab> tabs, ExplorerTab? toggled = null)
    {
        var ordered = tabs.ToArray();
        foreach (var group in tabs.GroupBy(t => t.GroupId))
        {
            var members = group.Where(t => t != toggled).OrderByDescending(t => t.IsLocked).ToList();
            if (toggled != null && toggled.GroupId == group.Key)
                members.Insert(members.Count(t => t.IsLocked), toggled);
            var slots = tabs.Select((tab, index) => (tab, index)).Where(pair => pair.tab.GroupId == group.Key).Select(pair => pair.index).ToArray();
            for (int i = 0; i < slots.Length; i++) ordered[slots[i]] = members[i];
        }
        for (int i = 0; i < ordered.Length; i++)
            if (tabs[i] != ordered[i]) tabs.Move(tabs.IndexOf(ordered[i]), i);
    }
}
