using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using FastExplorer.Services;

namespace FastExplorer.Helpers;

internal partial class ConflictListView : UserControl, INotifyPropertyChanged
{
    private readonly ConflictPrompt _prompt;
    private readonly Action<string> _finish;
    private CancellationTokenSource? _loading;
    private Task? _loadTask;
    private bool _stopped;
    private bool _bulkUpdate;
    private ComboBox? _openDropDown;
    internal IReadOnlyList<ConflictListRow> Rows { get; }
    public bool CanContinue { get; private set; }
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
        var actions = ConflictListRow.CreateActions();
        Rows = paths.Where(path => prompt.Operation.Choices.Count == 0 ||
                !prompt.Operation.Choices.ContainsKey(FileTransferContext.ChoiceKey(path.Source, path.Destination)))
            .Select(path => new ConflictListRow(path, sourceBase, destinationBase, actions)).ToArray();
        InitializeComponent();
        ConflictRows.ItemsSource = Rows;
        BulkAction.ItemsSource = actions; BulkAction.SelectedIndex = 0;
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

    internal Task InitializeAsync() => _loadTask ??= _stopped ? Task.CompletedTask : LoadAsync();
    private async Task LoadAsync()
    {
        using var loading = _loading = new CancellationTokenSource();
        var token = loading.Token;
        int next = -1;
        // Only file I/O runs here. Shell images remain on their existing STA workers.
        async Task ReadRows()
        {
            var batch = new List<(ConflictListRow Row, ConflictDetails? Details, string? Error)>(8);
            while (!token.IsCancellationRequested)
            {
                long started = Environment.TickCount64;
                do
                {
                    token.ThrowIfCancellationRequested();
                    int index = Interlocked.Increment(ref next);
                    if (index >= Rows.Count) break;
                    var row = Rows[index];
                    try { batch.Add((row, ConflictDetails.Capture(row.Path, token), null)); }
                    catch (OperationCanceledException) when (token.IsCancellationRequested) { throw; }
                    catch (Exception ex) { batch.Add((row, null, ex.Message)); }
                } while (batch.Count < 8 && Environment.TickCount64 - started < 16);
                if (batch.Count == 0) return;
                await Dispatcher.InvokeAsync(() =>
                {
                    foreach (var (row, details, error) in batch)
                    {
                        if (_stopped) return;
                        row.SetDetails(details, error == null ? null :
                            ConflictResolutionView.Text("ConflictReadError", "ファイル情報を取得できません。戻って再確認するか、操作をキャンセルしてください。") + "\n" + error);
                    }
                    UpdateStatus();
                }, DispatcherPriority.Background, token);
                batch.Clear();
            }
        }

        int workers = Math.Min(4, Rows.Count);
        try { await Task.WhenAll(Enumerable.Range(0, workers).Select(_ => Task.Run(ReadRows, token))); }
        catch (OperationCanceledException) when (token.IsCancellationRequested) { }
        finally { _loading = null; }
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
        int pending = 0, loading = 0;
        bool failed = false;
        foreach (var row in Rows)
        {
            if (row.Action == ConflictAction.Skip) continue;
            if (row.Action == ConflictAction.Unselected) pending++;
            if (row.Error != null) failed = true;
            else if (row.Details == null) loading++;
        }
        Status.Text = failed
            ? ConflictResolutionView.Text("ConflictListError", "情報を確認できない項目があります。詳細を確認し、キャンセルして再試行してください。")
            : pending > 0
                ? string.Format(ConflictResolutionView.Text("ConflictSelectRemaining", "Choose an action for {0} more items."), pending)
                    + (loading > 0 ? " " + string.Format(ConflictResolutionView.Text("ConflictCheckingRemaining", "Checking information for {0} items…"), loading) : "")
                : loading > 0
                    ? string.Format(ConflictResolutionView.Text("ConflictCheckingRemaining", "Checking information for {0} items…"), loading)
                    : ConflictResolutionView.Text("ConflictReadyToContinue", "Select Continue to apply your choices.");
        bool ready = Rows.Count > 0 && pending == 0 && loading == 0 && !failed;
        if (CanContinue == ready) return;
        CanContinue = ready;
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
        if (_stopped || !CanContinue) return;
        StopLoading();
        string current = "No";
        foreach (var row in Rows)
        {
            string answer = row.Action switch { ConflictAction.Replace => "Yes", ConflictAction.KeepBoth => "KeepBoth", _ => "No" };
            if (row.Path == _prompt.Current) current = answer;
            else _prompt.Operation.SetChoice(row.Path.Source, row.Path.Destination,
                row.Action == ConflictAction.Skip ? ConflictChoice.Skip : row.Details!.Snapshot with { Answer = answer });
        }
        _finish(current);
    }

    internal void StopLoading()
    {
        if (_stopped) return;
        _stopped = true;
        _loading?.Cancel();
        foreach (var row in Rows) row.PropertyChanged -= RowChanged;
    }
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
