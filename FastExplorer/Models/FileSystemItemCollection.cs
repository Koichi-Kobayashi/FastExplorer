using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;

namespace FastExplorer.Models;

/// <summary>空の初回一覧だけを一度の通知で公開し、その後は通常の個別通知で更新する。</summary>
internal sealed class FileSystemItemCollection : ObservableCollection<FileSystemItem>
{
    internal void Initialize(IReadOnlyList<FileSystemItem> snapshot)
    {
        if (Count != 0) throw new InvalidOperationException("初回公開には空のコレクションが必要です。");
        CheckReentrancy();
        // メタデータはworkerで準備済み。公開前なので項目ごとの通知は不要。
        if (Items is List<FileSystemItem> list) list.EnsureCapacity(snapshot.Count);
        foreach (var item in snapshot) Items.Add(item);
        OnPropertyChanged(new PropertyChangedEventArgs(nameof(Count)));
        OnPropertyChanged(new PropertyChangedEventArgs("Item[]"));
        OnCollectionChanged(new NotifyCollectionChangedEventArgs(NotifyCollectionChangedAction.Reset));
    }
}
