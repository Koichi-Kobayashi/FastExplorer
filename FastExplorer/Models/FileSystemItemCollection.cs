using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;

namespace FastExplorer.Models;

/// <summary>初回表示とフォルダー移動は一度の通知で公開し、同じ一覧の更新は個別通知で行う。</summary>
internal sealed class FileSystemItemCollection : ObservableCollection<FileSystemItem>
{
    internal void Initialize(IReadOnlyList<FileSystemItem> snapshot)
    {
        if (Count != 0) throw new InvalidOperationException("初回公開には空のコレクションが必要です。");
        ReplaceSnapshot(snapshot);
    }

    internal void ReplaceSnapshot(IReadOnlyList<FileSystemItem> snapshot)
    {
        CheckReentrancy();
        // 移動先を公開するまで旧一覧を維持し、途中の空表示や段階的な描画を避ける。
        if (Items is List<FileSystemItem> list) list.EnsureCapacity(snapshot.Count);
        Items.Clear();
        foreach (var item in snapshot) Items.Add(item);
        OnPropertyChanged(new PropertyChangedEventArgs(nameof(Count)));
        OnPropertyChanged(new PropertyChangedEventArgs("Item[]"));
        OnCollectionChanged(new NotifyCollectionChangedEventArgs(NotifyCollectionChangedAction.Reset));
    }
}
