using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Services;
using Button = System.Windows.Controls.Button;
using CheckBox = System.Windows.Controls.CheckBox;
using TextBlock = System.Windows.Controls.TextBlock;

namespace FastExplorer.Helpers;

// The same content is hosted by ContentDialog and its window fallback. No file I/O runs on the UI thread.
internal sealed class ConflictResolutionView : StackPanel
{
    private readonly ConflictPrompt _prompt;
    private readonly Action<string> _finish;
    private CancellationTokenSource? _loading;
    private Button? _compare;
    private readonly List<(ConflictDetails Details, CheckBox Source, CheckBox Destination)> _rows = new();
    internal bool IsComparing { get; private set; }
    internal bool ApplyAll { get; set; }
    internal bool IsListMode => !_prompt.Single;
    internal ConflictListView? ListView { get; private set; }
    internal static string Text(string key, string fallback) => LocalizationHelper.GetString(key, fallback);
    internal static string FormatSize(long bytes) => string.Format(Text("ConflictSizeBytes", "{0:N0} bytes"), bytes);

    internal ConflictResolutionView(ConflictPrompt prompt, Action<string> finish)
    {
        _prompt = prompt; _finish = finish;
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.Continue);
        if (IsListMode)
        {
            ListView = new ConflictListView(prompt, finish);
            Children.Add(ListView);
        }
        else ShowMain();
    }

    private static TextBlock Label(string text, double size = 14) => new()
    {
        Text = text, FontSize = size, TextWrapping = TextWrapping.Wrap,
        Margin = new Thickness(0, 4, 0, 8)
    };

    private static Button Command(string text, Action action)
    {
        var button = new Button
        {
            Content = Label(text, 16), HorizontalContentAlignment = HorizontalAlignment.Left,
            HorizontalAlignment = HorizontalAlignment.Stretch, Padding = new Thickness(14, 6, 14, 6),
            Margin = new Thickness(0, 4, 0, 4), MinHeight = 44
        };
        button.Click += (_, _) => action();
        return button;
    }

    private void ShowMain()
    {
        Children.Clear(); _rows.Clear(); IsComparing = false;
        Children.Add(Label(Text("ConflictExists", "コピー先に同じ名前のファイルがあります。")));
        var inventory = _prompt.Operation.Conflicts;
        Children.Add(Label(_prompt.Single ? Text("ConflictSingle", "競合するファイル: 1件（確認時点）")
            : inventory?.Complete == true ? string.Format(Text("ConflictCount", "競合するファイル: {0}件（確認時点）"), inventory.Paths.Count)
            : Text("ConflictUnknown", "競合件数は未確定です。見つかった競合から順に確認します。")));
        Children.Add(Label(Path.GetFileName(_prompt.Current.Source), 18));
        Children.Add(Label(Text("ConflictFrom", "コピー元") + ": " + _prompt.Current.Source));
        Children.Add(Label(Text("ConflictTo", "コピー先") + ": " + _prompt.Current.Destination));
        if (!_prompt.Single)
        {
            var all = new CheckBox
            {
                Content = Text("ConflictApplyAll", "この操作の以降の競合にも適用する"),
                IsChecked = ApplyAll, Margin = new Thickness(0, 8, 0, 8)
            };
            all.Checked += (_, _) => ApplyAll = true; all.Unchecked += (_, _) => ApplyAll = false;
            Children.Add(all);
        }
        Children.Add(Command(Text("ConflictReplace", "ファイルを置き換える"), () => Choose("Yes")));
        Children.Add(Command(Text("ConflictSkip", "ファイルは置き換えずスキップする"), () => Choose("No")));
        _compare = Command(_prompt.Single ? Text("ConflictCompare", "ファイルの情報を比較する")
            : Text("ConflictDecide", "ファイルごとに決定する"), () => _ = ShowComparisonAsync());
        Children.Add(_compare);
    }

    internal void Choose(string answer)
        => _finish(ApplyAll && !_prompt.Single ? answer == "Yes" ? "YesToAll" : "NoToAll" : answer);

    internal void StopLoading() { _loading?.Cancel(); ListView?.StopLoading(); }

    internal bool GoBack()
    {
        if (IsListMode) return ListView?.CloseDetails() == true;
        if (!IsComparing) return false;
        StopLoading(); ShowMain(); _compare?.Focus();
        return true;
    }

    internal async Task ShowComparisonAsync()
    {
        StopLoading();
        var loading = _loading = new CancellationTokenSource();
        IsComparing = true; Children.Clear(); _rows.Clear();
        Children.Add(Command(Text("ConflictBack", "戻る"), () => GoBack()));
        var status = Label(Text("ConflictLoading", "ファイル情報を読み込んでいます…")); Children.Add(status);
        var paths = _prompt.Pending;
        try
        {
            var details = await Task.Run(() => paths.Select(path =>
            {
                loading.Token.ThrowIfCancellationRequested();
                return ConflictDetails.Capture(path);
            }).ToArray(), loading.Token);
            if (loading.IsCancellationRequested) return;
            Children.Remove(status);
            Children.Add(Label(Text("ConflictSelect", "残すファイルを選択してください。両方を選ぶと、コピー元を別の名前で保存します。")));
            if (!_prompt.Single) Children.Add(Label(string.Format(Text("ConflictBatchLimit", "この画面では最大{0}件を判断します。残りや新しい競合は続けて確認します。"), TransferConflicts.ComparisonLimit)));
            var bulk = new WrapPanel();
            foreach (var (label, source, destination) in new[]
            {
                (Text("ConflictAllSource", "すべてコピー元"), true, false),
                (Text("ConflictAllDestination", "すべてコピー先"), false, true),
                (Text("ConflictAllBoth", "すべて両方保持"), true, true)
            })
            {
                var button = Command(label, () => SelectAll(source, destination));
                button.Margin = new Thickness(0, 4, 8, 4); bulk.Children.Add(button);
            }
            Children.Add(bulk);
            var rows = new StackPanel();
            var proceed = Command(Text("ConflictContinue", "続行"), ApplyChoices);
            foreach (var detail in details)
            {
                var grid = new Grid { Margin = new Thickness(0, 6, 0, 6) };
                grid.ColumnDefinitions.Add(new ColumnDefinition()); grid.ColumnDefinitions.Add(new ColumnDefinition());
                var from = new CheckBox { Content = Information(detail, true), IsChecked = false, Margin = new Thickness(4), HorizontalContentAlignment = HorizontalAlignment.Stretch };
                var to = new CheckBox { Content = Information(detail, false), IsChecked = true, Margin = new Thickness(4), HorizontalContentAlignment = HorizontalAlignment.Stretch };
                Grid.SetColumn(to, 1); grid.Children.Add(from); grid.Children.Add(to); rows.Children.Add(grid);
                _rows.Add((detail, from, to));
                void Update(object sender, RoutedEventArgs args) => proceed.IsEnabled = _rows.All(row => row.Source.IsChecked == true || row.Destination.IsChecked == true);
                from.Checked += Update; from.Unchecked += Update; to.Checked += Update; to.Unchecked += Update;
            }
            Children.Add(new ScrollViewer { Content = rows, MaxHeight = Math.Max(100, Math.Min(300, (Application.Current?.MainWindow?.ActualHeight ?? 800) * .35)), VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled });
            Children.Add(proceed); proceed.Focus();
        }
        catch (OperationCanceledException) { }
        catch (Exception error)
        {
            if (!loading.IsCancellationRequested)
                status.Text = Text("ConflictReadError", "ファイル情報を取得できません。戻って再確認するか、操作をキャンセルしてください。") + "\n" + error.Message;
        }
    }

    private static StackPanel Information(ConflictDetails details, bool source)
    {
        var path = source ? details.Path.Source : details.Path.Destination;
        var panel = new StackPanel();
        panel.Children.Add(Label(source ? Text("ConflictFrom", "コピー元") : Text("ConflictTo", "コピー先")));
        panel.Children.Add(Label(Path.GetFileName(path), 16));
        panel.Children.Add(Label(Path.GetDirectoryName(path) ?? path));
        panel.Children.Add(Label($"{FormatSize(source ? details.SourceSize : details.DestinationSize)}\n{(source ? details.SourceModified : details.DestinationModified):g}\n{Path.GetExtension(path)}"));
        return panel;
    }

    internal void SelectAll(bool source, bool destination)
    {
        foreach (var row in _rows) { row.Source.IsChecked = source; row.Destination.IsChecked = destination; }
    }

    internal void SetChoice(int index, bool source, bool destination)
    { _rows[index].Source.IsChecked = source; _rows[index].Destination.IsChecked = destination; }

    internal void ApplyChoices()
    {
        if (_rows.Count == 0 || _rows.Any(row => row.Source.IsChecked != true && row.Destination.IsChecked != true)) return;
        string current = "No";
        foreach (var row in _rows)
        {
            string answer = row.Source.IsChecked == true ? row.Destination.IsChecked == true ? "KeepBoth" : "Yes" : "No";
            if (row.Details.Path == _prompt.Current) current = answer;
            else _prompt.Operation.SetChoice(row.Details.Path.Source, row.Details.Path.Destination, row.Details.Snapshot with { Answer = answer });
        }
        _finish(current);
    }
}
