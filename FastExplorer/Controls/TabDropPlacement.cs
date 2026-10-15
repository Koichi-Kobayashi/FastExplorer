using FastExplorer.Models;

namespace FastExplorer.Controls;

/// <summary>A model-only insertion plan shared by feedback and drop execution.</summary>
internal sealed record TabDropPlacement(string? GroupId, ExplorerTab? Anchor, bool After, ExplorerTab[] Order, ExplorerTab[] Moving)
{
    internal static TabDropPlacement ForTab(IEnumerable<ExplorerTab> source, ExplorerTab tab,
        string? groupId, ExplorerTab? anchor, bool after)
    {
        var order = source.ToList();
        int old = order.IndexOf(tab);
        int index = anchor == null ? order.Count : order.IndexOf(anchor) + (after ? 1 : 0);
        if (anchor == null && groupId != null)
        {
            var last = order.LastOrDefault(t => t != tab && t.GroupId == groupId);
            if (last != null) index = order.IndexOf(last) + 1;
            else if (old >= 0 && tab.GroupId == groupId) index = old;
        }
        if (ReferenceEquals(anchor, tab)) index = old;
        else if (old >= 0 && old < index) index--;
        order.Remove(tab);
        order.Insert(Math.Clamp(index, 0, order.Count), tab);
        var normalized = TabOrderRules.OrderedLocks(order, moving: tab, membership: groupId);
        // Execute directly at the normalized position so the native API and preview agree.
        int final = Array.IndexOf(normalized, tab);
        var next = normalized.Skip(final + 1).FirstOrDefault(t => groupId == null || t.GroupId == groupId);
        var previous = normalized.Take(final).LastOrDefault(t => groupId == null || t.GroupId == groupId);
        return new(groupId, next ?? previous, next == null, normalized, [tab]);
    }

    internal static TabDropPlacement ForGroup(IEnumerable<ExplorerTab> source, ExplorerTab[] members,
        string? targetGroup, ExplorerTab? anchor, bool after)
    {
        var order = source.Except(members).ToList();
        if (targetGroup != null)
            anchor = after ? order.LastOrDefault(t => t.GroupId == targetGroup) : order.FirstOrDefault(t => t.GroupId == targetGroup);
        int index = anchor == null ? order.Count : order.IndexOf(anchor) + (after ? 1 : 0);
        order.InsertRange(Math.Clamp(index, 0, order.Count), members);
        return new(targetGroup, anchor, after, TabOrderRules.OrderedLocks(order,
            membership: Guid.NewGuid().ToString(), movingMembers: members.ToHashSet()), members);
    }
}
