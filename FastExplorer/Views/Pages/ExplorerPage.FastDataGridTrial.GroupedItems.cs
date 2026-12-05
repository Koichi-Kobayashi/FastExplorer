#if FASTDATAGRID_TRIAL
using System.Collections;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Windows.Data;
using FastDataGrid;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private sealed class IndexedFileView : IReadOnlyList<FileSystemItem>, IFastDataGridGroupedItems,
        INotifyCollectionChanged, IDisposable
    {
        private sealed record GroupKey(GroupKey? Parent, object? Name);
        private sealed record Heading(CollectionViewGroup Group, GroupKey Key, FastDataGridGroupHeader Header);
        private readonly record struct Run(int Visible, int Original, IList Items)
        {
            internal int Count => Items?.Count ?? 0;
        }

        private readonly HashSet<GroupKey> collapsed = [];
        private readonly List<Run> runs = [];
        private readonly List<Heading> headings = [];
        private FastDataGridGroupHeader[] headers = [];
        private GroupDescription? description;
        private int visibleCount;

        internal IndexedFileView(ListCollectionView view)
        {
            View = view;
            RebuildGroups();
            CollectionChangedEventManager.AddHandler(view, ForwardChanges);
        }

        internal ListCollectionView View { get; }
        public IReadOnlyList<FastDataGridGroupHeader> GroupHeaders => headers;
        public int Count => headers.Length == 0 ? View.Count : visibleCount;
        public FileSystemItem this[int index]
        {
            get
            {
                ArgumentOutOfRangeException.ThrowIfNegative(index);
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, Count);
                if (headers.Length == 0) return (FileSystemItem)View.GetItemAt(index);
                var run = FindRun(index, original: false);
                return (FileSystemItem)run.Items[index - run.Visible]!;
            }
        }

        internal int IndexOf(FileSystemItem item)
        {
            int original = View.IndexOf(item);
            if (original < 0 || headers.Length == 0) return original;
            var run = FindRun(original, original: true);
            return run.Count == 0 ? -1 : run.Visible + original - run.Original;
        }

        private Run FindRun(int index, bool original)
        {
            int low = 0, high = runs.Count;
            while (low < high)
            {
                int middle = low + (high - low) / 2;
                var run = runs[middle];
                var first = original ? run.Original : run.Visible;
                if (index < first) high = middle;
                else if (index >= first + run.Count) low = middle + 1;
                else return run;
            }
            return default;
        }

        private void RebuildGroups()
        {
            var current = View.GroupDescriptions.FirstOrDefault();
            if (!ReferenceEquals(description, current)) collapsed.Clear();
            description = current;
            runs.Clear();
            headings.Clear();
            visibleCount = 0;
            if (View.Groups is { } groups)
            {
                int original = 0;
                foreach (CollectionViewGroup group in groups) AddGroup(group, null, 0, ref original);
            }
            headers = headings.Select(heading => heading.Header).ToArray();
        }

        private void AddGroup(CollectionViewGroup group, GroupKey? parent, int depth, ref int original)
        {
            var key = new GroupKey(parent, group.Name);
            bool expanded = group.Name is DownloadsDateGroupConverter.GroupName date
                ? date.IsExpanded : !collapsed.Contains(key);
            // 日付グループでは、標準表示と同様に件数のボタンからグループ内をまとめて選択できるようにする。
            var header = group.Name is DownloadsDateGroupConverter.GroupName dateName
                ? new FastDataGridGroupHeader(visibleCount, dateName.ToString(), expanded, depth)
                    { SelectionLabel = group.ItemCount.ToString("N0") }
                : new FastDataGridGroupHeader(visibleCount, $"{group.Name} ({group.ItemCount:N0})", expanded, depth);
            headings.Add(new(group, key, header));
            if (expanded && !group.IsBottomLevel)
            {
                foreach (CollectionViewGroup child in group.Items) AddGroup(child, key, depth + 1, ref original);
                return;
            }
            if (expanded && group.ItemCount > 0)
            {
                runs.Add(new(visibleCount, original, group.Items));
                visibleCount += group.ItemCount;
            }
            original += group.ItemCount;
        }

        public void SetGroupExpanded(int groupIndex, bool isExpanded)
        {
            var heading = headings[groupIndex];
            if (heading.Header.IsExpanded == isExpanded) return;

            // 折りたたんだ分だけ選択インデックスをずらし、別グループの選択を維持する。
            int first = heading.Header.FirstRow;
            int previousCount = Count;
            IList? removed = isExpanded ? null : GetGroupItems(heading);
            if (heading.Group.Name is DownloadsDateGroupConverter.GroupName date)
                date.IsExpanded = isExpanded;
            else if (isExpanded) collapsed.Remove(heading.Key);
            else collapsed.Add(heading.Key);
            RebuildGroups();

            var changed = isExpanded ? GetGroupItems(headings[groupIndex]) : removed!;
            var action = isExpanded ? NotifyCollectionChangedAction.Add : NotifyCollectionChangedAction.Remove;
            var change = Count == previousCount ? new NotifyCollectionChangedEventArgs(NotifyCollectionChangedAction.Reset)
                : new NotifyCollectionChangedEventArgs(action, changed, first);
            CollectionChanged?.Invoke(this, change);
        }

        private IList GetGroupItems(Heading heading)
        {
            if (heading.Group.IsBottomLevel) return heading.Group.Items;
            int index = headings.IndexOf(heading) + 1;
            while (index < headings.Count && headings[index].Header.Depth > heading.Header.Depth) index++;
            int end = index < headings.Count ? headings[index].Header.FirstRow : Count;
            return Enumerable.Range(heading.Header.FirstRow, end - heading.Header.FirstRow)
                .Select(row => this[row]).ToArray();
        }

        public event NotifyCollectionChangedEventHandler? CollectionChanged;

        public IEnumerator<FileSystemItem> GetEnumerator()
        {
            if (headers.Length == 0) return View.Cast<FileSystemItem>().GetEnumerator();
            return EnumerateGroups().GetEnumerator();

            IEnumerable<FileSystemItem> EnumerateGroups()
            {
                foreach (var run in runs)
                    for (int index = 0; index < run.Count; index++)
                        yield return (FileSystemItem)run.Items[index]!;
            }
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        private void ForwardChanges(object? sender, NotifyCollectionChangedEventArgs e)
        {
            if (View.Groups is not null || headers.Length > 0)
            {
                RebuildGroups();
                e = new NotifyCollectionChangedEventArgs(NotifyCollectionChangedAction.Reset);
            }
            CollectionChanged?.Invoke(this, e);
        }

        public void Dispose() => CollectionChangedEventManager.RemoveHandler(View, ForwardChanges);
    }
}
#endif