namespace FastExplorer.Controls;

/// <summary>現在地を残して階層と文字列の幅を割り当てる。幅はViewで測定する。</summary>
internal static class BreadcrumbLayout
{
    internal sealed record Entry(int Index, double Width); // -1 は省略ボタン

    internal static IReadOnlyList<Entry> Calculate(double available, IReadOnlyList<double> widths,
        double separatorWidth, double overflowWidth)
    {
        if (widths.Count == 0) return Array.Empty<Entry>();
        available = double.IsNaN(available) ? 0 : Math.Max(0, available);
        var visible = Enumerable.Range(0, widths.Count).ToList();
        var current = widths.Count - 1;
        var parent = current - 1;

        List<int> Entries()
        {
            if (visible.Count == widths.Count) return new(visible);
            var entries = new List<int>();
            bool hasRoot = visible[0] == 0;
            if (hasRoot) entries.Add(0);
            entries.Add(-1);
            entries.AddRange(visible.Skip(hasRoot ? 1 : 0));
            return entries;
        }
        double Preferred(int i) => i < 0 ? overflowWidth : widths[i];
        double Minimum(int i) => i < 0 ? overflowWidth : Math.Min(widths[i], i == current ? 80 : i == parent ? 64 : 48);
        double WithFullCurrent(int i) => i == current ? Preferred(i) : Minimum(i);
        double Total(List<int> entries, Func<int, double> width) => entries.Sum(width) + separatorWidth * (entries.Count - 1);

        var entries = Entries();
        // 文字列をさらに縮める前に、ルートと親の間を先頭側から省略する。
        for (int i = 1; i < parent && Total(entries, Preferred) > available; i++)
        {
            visible.Remove(i);
            entries = Entries();
        }
        if (Total(entries, Preferred) <= available)
            return entries.Select(i => new Entry(i, Preferred(i))).ToArray();

        // 現在地の表示幅を確保してから、親やルートを残せるか判断する。
        if (Total(entries, WithFullCurrent) > available && current > 1)
        {
            visible.Remove(0);
            entries = Entries();
        }
        if (Total(entries, WithFullCurrent) > available && parent >= 0)
        {
            visible.Remove(parent);
            entries = Entries();
        }
        if (Total(entries, Minimum) > available ||
            (widths[current] <= available && Total(entries, WithFullCurrent) > available))
        {
            // 省略ボタンで現在地が切れる場合、上位階層は現在地のメニューにまとめる。
            return new[] { new Entry(current, Math.Min(widths[current], available)) };
        }

        var assigned = entries.ToDictionary(i => i, Minimum);
        var extra = available - Total(entries, Minimum);
        foreach (var i in entries.Where(i => i >= 0).OrderByDescending(i => i))
        {
            var addition = Math.Min(extra, Preferred(i) - assigned[i]);
            assigned[i] += addition;
            extra -= addition;
        }
        return entries.Select(i => new Entry(i, assigned[i])).ToArray();
    }
}
