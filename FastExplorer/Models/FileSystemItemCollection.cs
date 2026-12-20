using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;

namespace FastExplorer.Models;

/// <summary>初回表示・フォルダー移動・並べ替えの結果を一度の通知で公開する。</summary>
internal sealed class FileSystemItemCollection : ObservableCollection<FileSystemItem>
{
    internal static readonly NotifyCollectionChangedEventArgs ReorderNotification = new(NotifyCollectionChangedAction.Reset);

    internal void Initialize(IReadOnlyList<FileSystemItem> snapshot)
    {
        if (Count != 0) throw new InvalidOperationException("初回公開には空のコレクションが必要です。");
        ReplaceSnapshot(snapshot);
    }

    internal void ReplaceSnapshot(IReadOnlyList<FileSystemItem> snapshot, bool reordered = false)
    {
        CheckReentrancy();
        // 移動先を公開するまで旧一覧を維持し、途中の空表示や段階的な描画を避ける。
        if (Items is List<FileSystemItem> list)
        {
            list.Clear();
            list.AddRange(snapshot);
        }
        else
        {
            Items.Clear();
            foreach (var item in snapshot) Items.Add(item);
        }
        OnPropertyChanged(new PropertyChangedEventArgs(nameof(Count)));
        OnPropertyChanged(new PropertyChangedEventArgs("Item[]"));
        OnCollectionChanged(reordered ? ReorderNotification : new NotifyCollectionChangedEventArgs(NotifyCollectionChangedAction.Reset));
    }
}
