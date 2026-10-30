using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Services;

namespace FastExplorer.Helpers;

internal partial class ConflictListView : UserControl, INotifyPropertyChanged
{
    private readonly ConflictPrompt _prompt;
    private readonly Action<string> _finish;
    private readonly CancellationTokenSource _loading = new();
    private Task? _loadTask;
    private bool _bulkUpdate;
    private ComboBox? _openDropDown;
    internal IReadOnlyList<ConflictListRow> Rows { get; }
    public bool CanContinue => Rows.Count > 0 && Rows.All(row => row.Action != ConflictAction.Unselected && row.Details != null && row.Error == null);
    public event PropertyChangedEventHandler? PropertyChanged;

    internal ConflictListView(ConflictPrompt prompt, Action<string> finish)
    {
        _prompt = prompt; _finish = finish;
        var paths = prompt.KnownPending;
        // Planned roots preserve folder context even when only one nested conflict is known.
        var planned = prompt.Operation.Items;
        var sourceBase = ConflictListRow.CommonParent(planned.Count > 0
            ? planned.Select(item => item.SourcePath) : paths.Select(path => path.Source));
        var destinationBase = ConflictListRow.CommonParent(planned.Count > 0
            ? planned.Select(item => item.RequestedDestinationPath) : paths.Select(path => path.Destination));
        Rows = paths.Select(path => new ConflictListRow(path, sourceBase, destinationBase)).ToArray();
        InitializeComponent();
        ConflictRows.ItemsSource = Rows;
        BulkAction.ItemsSource = ConflictListRow.CreateActions(); BulkAction.SelectedIndex = 0;
        BulkLabel.Text = ConflictResolutionView.Text("ConflictBulkLabel", "表示中のすべての競合する項目に適用");
        Summary.Text = string.Format(ConflictResolutionView.Text(Rows.Count == 1 ? "ConflictListCountOne" : "ConflictListCount", "{0}件の競合が見つかりました。"), Rows.Count);
        if (prompt.Operation.Conflicts?.Complete != true)
            Summary.Text = string.Format(ConflictResolutionView.Text("ConflictListUnknown", "確認済みの競合{0}件を表示しています。件数は未確定で、ほかにも競合が見つかる場合があります。"), Rows.Count);
        foreach (var row in Rows) row.PropertyChanged += RowChanged;
        UpdateStatus();
        Loaded += async (_, _) => await InitializeAsync();
        SizeChanged += (_, _) =>
        {
            bool compact = ActualWidth < 540;
            foreach (var row in Rows) row.IsCompact = compact;
            BulkOperationColumn.Width = new GridLength(compact ? 0 : 230);
            Grid.SetColumnSpan(BulkLabel, compact ? 2 : 1);
            Grid.SetColumn(BulkAction, compact ? 0 : 1);
            Grid.SetRow(BulkAction, compact ? 1 : 0);
            Grid.SetColumnSpan(BulkAction, compact ? 2 : 1);
            BulkAction.Margin = new Thickness(0, compact ? 8 : 0, 0, 0);
        };
    }

    internal Task InitializeAsync() => _loadTask ??= LoadAsync();
    private async Task LoadAsync()
    {
        // Paths are immediately visible. Content snapshots are read off the UI thread before Continue can be enabled.
        foreach (var row in Rows)
        {
            if (_loading.IsCancellationRequested) break;
            ConflictDetails? details = null; string? error = null;
            try { details = await Task.Run(() => ConflictDetails.Capture(row.Path), _loading.Token); }
            catch (OperationCanceledException) { break; }
            catch (Exception ex) { error = ConflictResolutionView.Text("ConflictReadError", "ファイル情報を取得できません。戻って再確認するか、操作をキャンセルしてください。") + "\n" + ex.Message; }
            if (_loading.IsCancellationRequested) break;
            row.SetDetails(details, error);
            UpdateStatus();
        }
    }

    private void RowChanged(object? sender, PropertyChangedEventArgs args)
    {
        if (args.PropertyName != nameof(ConflictListRow.Action)) return;
        if (_bulkUpdate) return;
        _bulkUpdate = true; BulkAction.SelectedIndex = 0; _bulkUpdate = false;
        UpdateStatus();
    }

    private void UpdateStatus()
    {
        int pending = Rows.Count(row => row.Action == ConflictAction.Unselected);
        int loading = Rows.Count(row => row.Details == null && row.Error == null);
        Status.Text = Rows.Any(row => row.Error != null)
            ? ConflictResolutionView.Text("ConflictListError", "情報を確認できない項目があります。詳細を確認し、キャンセルして再試行してください。")
            : pending > 0
                ? string.Format(ConflictResolutionView.Text("ConflictSelectRemaining", "Choose an action for {0} more items."), pending)
                    + (loading > 0 ? " " + string.Format(ConflictResolutionView.Text("ConflictCheckingRemaining", "Checking information for {0} items…"), loading) : "")
                : loading > 0
                    ? string.Format(ConflictResolutionView.Text("ConflictCheckingRemaining", "Checking information for {0} items…"), loading)
                    : ConflictResolutionView.Text("ConflictReadyToContinue", "Select Continue to apply your choices.");
        PropertyChanged?.Invoke(this, new(nameof(CanContinue)));
    }

    private void BulkActionChanged(object sender, SelectionChangedEventArgs args)
    {
        if (!_bulkUpdate && BulkAction.SelectedValue is ConflictAction action) SetAll(action);
    }

    internal void SetAll(ConflictAction action)
    {
        _bulkUpdate = true;
        foreach (var row in Rows) row.Action = action;
        _bulkUpdate = false; UpdateStatus();
    }

    internal void ApplyChoices()
    {
        if (!CanContinue) return;
        string current = "No";
        foreach (var row in Rows)
        {
            string answer = row.Action switch { ConflictAction.Replace => "Yes", ConflictAction.KeepBoth => "KeepBoth", _ => "No" };
            if (row.Path == _prompt.Current) current = answer;
            else _prompt.Operation.SetChoice(row.Path.Source, row.Path.Destination, row.Details!.Snapshot with { Answer = answer });
        }
        _finish(current);
    }

    internal void StopLoading() => _loading.Cancel();
    internal bool CloseDetails()
    {
        if (_openDropDown is { IsDropDownOpen: true }) { _openDropDown.IsDropDownOpen = false; return true; }
        bool expanded = Rows.Any(row => row.DetailsExpanded);
        foreach (var row in Rows) row.DetailsExpanded = false;
        return expanded;
    }

    private void ActionDropDownOpened(object sender, EventArgs args) => _openDropDown = (ComboBox)sender;
    private void ActionDropDownClosed(object sender, EventArgs args) { if (ReferenceEquals(_openDropDown, sender)) _openDropDown = null; }
}
