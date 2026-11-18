using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.Windows;
using FastExplorer.Helpers;
using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private readonly HashSet<FileSystemItem> _statusObservedItems = new();
    private int _statusSizeRevision;
    private bool _statusRefreshPending;
    private int _selectionStatusDeferrals;
    internal Action<string> CopyStatusPathToClipboard { get; set; } = Clipboard.SetText;

    [ObservableProperty]
    private string _statusSelectionText = string.Empty;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CanCopyStatusPath))]
    [NotifyCanExecuteChangedFor(nameof(CopyStatusPathCommand))]
    private string _statusSelectedPath = string.Empty;

    [ObservableProperty]
    private string _statusSizeText = string.Empty;

    public bool CanCopyStatusPath => !string.IsNullOrEmpty(StatusSelectedPath);

    [RelayCommand(CanExecute = nameof(CanCopyStatusPath))]
    private void CopyStatusPath()
    {
        if (!CanCopyStatusPath) return;
        try { CopyStatusPathToClipboard(StatusSelectedPath); }
        catch (System.Runtime.InteropServices.ExternalException) { }
    }

    internal void RefreshStatusBar()
    {
        if (!_isBulkUpdatingItems) StatusBarText = Items.Count + LocalizationHelper.GetString("ItemsSuffix", "個の項目");
        if (_selectionStatusDeferrals > 0) return;
        var selected = SelectedItems.Count > 0 ? SelectedItems.Distinct().ToArray()
            : SelectedItem != null ? new[] { SelectedItem } : Array.Empty<FileSystemItem>();
        var observed = selected.ToHashSet();
        foreach (var item in _statusObservedItems.Except(observed).ToArray())
        {
            item.PropertyChanged -= OnStatusItemChanged;
            _statusObservedItems.Remove(item);
        }
        foreach (var item in observed.Except(_statusObservedItems).ToArray())
        {
            item.PropertyChanged += OnStatusItemChanged;
            _statusObservedItems.Add(item);
        }

        StatusSelectedPath = selected.Length == 1 ? selected[0].FullPath : string.Empty;
        StatusSelectionText = selected.Length switch
        {
            0 => string.Empty,
            1 => StatusSelectedPath,
            _ => string.Format(CultureInfo.CurrentCulture,
                LocalizationHelper.GetString("StatusSelectedCount", "{0}個の項目を選択"), selected.Length)
        };
        var files = selected.Where(item => !item.IsDirectory && !item.IsNetworkResource).ToArray();
        int revision = ++_statusSizeRevision;
        if (files.Length == 0) StatusSizeText = string.Empty;
        else if (files.All(item => item.HasCachedSize))
            StatusSizeText = FormatStatusSize(files.Sum(item => (double)Math.Max(0, item.Size)), selected.Length > 1);
        else
        {
            StatusSizeText = string.Empty;
            _ = ResolveStatusSizesAsync(files, selected.Length > 1, revision);
        }
    }

    internal void BeginSelectionStatusUpdate() => ++_selectionStatusDeferrals;

    internal void EndSelectionStatusUpdate()
    {
        if (--_selectionStatusDeferrals == 0 && !_isClosed) RefreshStatusBar();
    }

    private static string FormatStatusSize(double bytes, bool multiple)
    {
        var size = FileSystemItem.FormatFileSize(bytes);
        return multiple ? string.Format(CultureInfo.CurrentCulture,
            LocalizationHelper.GetString("StatusTotalSize", "合計 {0}"), size) : size;
    }

    private async Task ResolveStatusSizesAsync(FileSystemItem[] files, bool multiple, int revision)
    {
        // サイズは一覧でも遅延取得される。未取得の選択ファイルだけをUIスレッドの外で解決する。
        // フォルダー列挙・再帰走査は行わず、選択変更後の結果は破棄する。
        double? total = await Task.Run<double?>(() =>
        {
            double bytes = 0;
            foreach (var file in files)
            {
                if (revision != System.Threading.Volatile.Read(ref _statusSizeRevision)) return null;
                bytes += Math.Max(0, file.Size);
            }
            return bytes;
        }).ConfigureAwait(false);
        if (total == null || _isClosed || revision != System.Threading.Volatile.Read(ref _statusSizeRevision)) return;
        void Apply()
        {
            if (!_isClosed && revision == _statusSizeRevision)
                StatusSizeText = FormatStatusSize(total.Value, multiple);
        }
        var dispatcher = _cachedDispatcher ?? Application.Current?.Dispatcher;
        if (dispatcher != null && !dispatcher.HasShutdownStarted) await dispatcher.InvokeAsync(Apply);
        else Apply();
    }

    private void OnStatusItemChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (!string.IsNullOrEmpty(e.PropertyName) && e.PropertyName is not (nameof(FileSystemItem.FullPath)
            or nameof(FileSystemItem.Size) or nameof(FileSystemItem.IsDirectory))) return;
        // 一覧の一括更新で選択項目すべてのメタデータが変わっても、合計計算は一度にまとめる。
        if (_isBulkUpdatingItems && _cachedDispatcher != null)
        {
            if (_statusRefreshPending) return;
            _statusRefreshPending = true;
            _cachedDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.DataBind, new Action(() =>
            {
                _statusRefreshPending = false;
                if (!_isClosed) RefreshStatusBar();
            }));
        }
        else RefreshStatusBar();
    }

    private void OnStatusLanguageChanged(object? sender, string language)
    {
        RefreshStatusBar();
        if (_groupBy != "None" || IsNetworkRoot) UpdateGrouping();
    }

    private void OnStatusItemsChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        if (e.Action == NotifyCollectionChangedAction.Reset && !ReferenceEquals(e, FileSystemItemCollection.ReorderNotification))
        {
            SelectedItem = null;
            SelectedItems.Clear();
        }
        else if (e.Action is NotifyCollectionChangedAction.Remove or NotifyCollectionChangedAction.Replace)
        {
            foreach (FileSystemItem item in e.OldItems!)
            {
                if (Items.Contains(item)) continue;
                SelectedItems.Remove(item);
                RepairRemovedPrimarySelection(item);
            }
        }
        if (!_isBulkUpdatingItems) StatusBarText = Items.Count + LocalizationHelper.GetString("ItemsSuffix", "個の項目");
    }

    private void RepairRemovedPrimarySelection(FileSystemItem removed)
    {
        if (!ReferenceEquals(SelectedItem, removed)) return;
        if (SelectedItems.Count == 0)
        {
            SelectedItem = null;
            return;
        }
        // SelectedItemへの書き込みは双方向Binding経由で一覧全体の選択を置き換える。
        // 残る選択がある場合は、まず一覧自身による代表項目の更新を待つ。
        void Repair()
        {
            if (!_isClosed && ReferenceEquals(SelectedItem, removed) && !Items.Contains(removed))
                SelectedItem = SelectedItems.FirstOrDefault();
        }
        if (_cachedDispatcher != null)
            _cachedDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.DataBind, new Action(Repair));
        else Repair();
    }

    partial void OnItemsChanging(System.Collections.ObjectModel.ObservableCollection<FileSystemItem> value)
        => _items.CollectionChanged -= OnStatusItemsChanged;

    partial void OnItemsChanged(System.Collections.ObjectModel.ObservableCollection<FileSystemItem> value)
    {
        value.CollectionChanged += OnStatusItemsChanged;
        var remaining = value.ToHashSet();
        foreach (var item in SelectedItems.Where(item => !remaining.Contains(item)).ToArray()) SelectedItems.Remove(item);
        if (SelectedItem != null && !remaining.Contains(SelectedItem)) SelectedItem = null;
        RefreshStatusBar();
    }

    private void CleanupStatusBar()
    {
        ++_statusSizeRevision;
        LocalizationHelper.LanguageChanged -= OnStatusLanguageChanged;
        Items.CollectionChanged -= OnStatusItemsChanged;
        foreach (var item in _statusObservedItems) item.PropertyChanged -= OnStatusItemChanged;
        _statusObservedItems.Clear();
    }
}
