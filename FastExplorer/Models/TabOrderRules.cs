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
        var result = OrderedLocks(tabs, toggled);
        for (int i = 0; i < result.Length; i++)
            if (tabs[i] != result[i]) tabs.Move(tabs.IndexOf(result[i]), i);
    }

    // Also used by drag previews, with a conceptual membership change (no model mutation).
    public static ExplorerTab[] OrderedLocks(IEnumerable<ExplorerTab> source, ExplorerTab? toggled = null,
        ExplorerTab? moving = null, string? membership = null, IReadOnlySet<ExplorerTab>? movingMembers = null)
    {
        var tabs = source.ToArray();
        string? Group(ExplorerTab tab) => ReferenceEquals(tab, moving) || movingMembers?.Contains(tab) == true ? membership : tab.GroupId;
        var ordered = tabs.ToArray();
        foreach (var group in tabs.GroupBy(Group))
        {
            var members = group.Where(t => t != toggled).OrderByDescending(t => t.IsLocked).ToList();
            if (toggled != null && Group(toggled) == group.Key)
                members.Insert(members.Count(t => t.IsLocked), toggled);
            var slots = tabs.Select((tab, index) => (tab, index)).Where(pair => Group(pair.tab) == group.Key).Select(pair => pair.index).ToArray();
            for (int i = 0; i < slots.Length; i++) ordered[slots[i]] = members[i];
        }
        // Ungrouped tabs occupy individual presentation blocks, not one fixed set of slots.
        // Pull their locked prefix across intervening groups without splitting those groups.
        var result = ordered.Where(t => Group(t) == null && t.IsLocked).ToList();
        result.AddRange(ordered.Where(t => Group(t) != null || !t.IsLocked));
        if (toggled is { GroupId: null, IsLocked: false } && result.Remove(toggled))
            result.Insert(result.Count(t => t.GroupId == null && t.IsLocked), toggled);
        return result.ToArray();
    }
}
