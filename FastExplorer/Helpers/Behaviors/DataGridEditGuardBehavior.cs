#nullable enable
using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace FastExplorer.Helpers.Behaviors;

public static class DataGridEditGuardBehavior
{
    public static readonly DependencyProperty IsEnabledProperty =
        DependencyProperty.RegisterAttached(
            "IsEnabled",
            typeof(bool),
            typeof(DataGridEditGuardBehavior),
            new PropertyMetadata(false, OnChanged));

    public static void SetIsEnabled(DependencyObject d, bool v)
        => d.SetValue(IsEnabledProperty, v);

    public static bool GetIsEnabled(DependencyObject d)
        => (bool)d.GetValue(IsEnabledProperty);

    public static readonly DependencyProperty RenameColumnSortMemberPathProperty =
        DependencyProperty.RegisterAttached(
            "RenameColumnSortMemberPath",
            typeof(string),
            typeof(DataGridEditGuardBehavior),
            new PropertyMetadata("Name"));

    public static string GetRenameColumnSortMemberPath(DependencyObject d)
        => (string)d.GetValue(RenameColumnSortMemberPathProperty);

    public static void SetRenameColumnSortMemberPath(DependencyObject d, string v)
        => d.SetValue(RenameColumnSortMemberPathProperty, v);

    private sealed class State
    {
        public bool IsRenaming;
        public DispatcherTimer? Timer;
        public object? PendingItem;
        public Point DownPos;
        public bool SuppressCommitOnce; // 次のフォーカス喪失時の CommitEdit を抑制
    }

    private static readonly DependencyProperty StateProperty =
        DependencyProperty.RegisterAttached(
            "State",
            typeof(State),
            typeof(DataGridEditGuardBehavior),
            new PropertyMetadata(null));

    private static State GetState(DataGrid g)
    {
        if (g.GetValue(StateProperty) is not State s)
        {
            s = new State();
            g.SetValue(StateProperty, s);
        }
        return s;
    }

    private static void OnChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
    {
        if (d is not DataGrid grid) return;

        if ((bool)e.NewValue)
        {
            // grid.PreviewKeyDown += OnPreviewKeyDown;  ← これをやめる
            grid.AddHandler(UIElement.PreviewKeyDownEvent,
                new KeyEventHandler(OnPreviewKeyDown), true);

            grid.PreviewMouseLeftButtonDown += OnMouseDown;
            grid.PreviewMouseLeftButtonUp += OnMouseUp;
            grid.PreviewMouseMove += OnMouseMove;
            grid.LostKeyboardFocus += OnLostFocus;
            grid.PreparingCellForEdit += OnPreparingCellForEdit;
        }
        else
        {
            grid.RemoveHandler(UIElement.PreviewKeyDownEvent,
                new KeyEventHandler(OnPreviewKeyDown));

            grid.PreviewMouseLeftButtonDown -= OnMouseDown;
            grid.PreviewMouseLeftButtonUp -= OnMouseUp;
            grid.PreviewMouseMove -= OnMouseMove;
            grid.LostKeyboardFocus -= OnLostFocus;
            grid.PreparingCellForEdit -= OnPreparingCellForEdit;
        }
    }

    private static void OnPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        var s = GetState(grid);

        if (!s.IsRenaming)
        {
            if (e.Key == Key.F2)
            {
                RequestRename(grid);
                e.Handled = true;
            }
            return;
        }

        // ===== 編集中 =====

        if (e.Key == Key.Enter)
        {
            CommitEdit(grid);
            e.Handled = true;
            return;
        }

        if (e.Key == Key.Escape)
        {
            CancelEdit(grid);
            e.Handled = true;
            return;
        }

        if (e.Key == Key.Back)
        {
            // ★戻るを確実に止める
            e.Handled = true;

            // ★TextBoxの削除を自前で実行
            var src = e.OriginalSource as DependencyObject;
            var tb = src as TextBox ?? VisualTreeUtil.FindAncestor<TextBox>(src)
                     ?? FindCurrentEditingTextBox(grid);

            if (tb != null)
            {
                DeleteBackspace(tb);
            }
            return;
        }
    }

    private static TextBox? FindCurrentEditingTextBox(DataGrid grid)
    {
        var cellInfo = grid.CurrentCell;
        if (cellInfo.Item == null || cellInfo.Column == null) return null;

        grid.ScrollIntoView(cellInfo.Item, cellInfo.Column);

        var row = (DataGridRow?)grid.ItemContainerGenerator.ContainerFromItem(cellInfo.Item);
        if (row == null) return null;

        row.ApplyTemplate();

        // 行の中のTextBox（編集テンプレ内）
        return VisualTreeUtil.FindDescendant<TextBox>(row);
    }

    private static void SendBackspaceToTextBox(TextBox tb)
    {
        // 選択があるなら削除
        if (tb.SelectionLength > 0)
        {
            var start = tb.SelectionStart;
            tb.Text = tb.Text.Remove(start, tb.SelectionLength);
            tb.SelectionStart = start;
            return;
        }

        // 1文字削除（キャレットの左）
        var i = tb.CaretIndex;
        if (i <= 0) return;

        tb.Text = tb.Text.Remove(i - 1, 1);
        tb.CaretIndex = i - 1;
    }

    private static void DeleteBackspace(TextBox tb)
    {
        // 選択範囲があればそれを削除
        if (tb.SelectionLength > 0)
        {
            int start = tb.SelectionStart;
            tb.Text = tb.Text.Remove(start, tb.SelectionLength);
            tb.SelectionStart = start;
            tb.SelectionLength = 0;
            return;
        }

        // キャレット左の1文字を削除
        int i = tb.CaretIndex;
        if (i <= 0) return;

        tb.Text = tb.Text.Remove(i - 1, 1);
        tb.CaretIndex = i - 1;
    }

    private static void OnMouseDown(object sender, MouseButtonEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        var s = GetState(grid);

        s.PendingItem = null;
        s.DownPos = e.GetPosition(grid);

        var row = VisualTreeUtil.FindAncestor<DataGridRow>(e.OriginalSource as DependencyObject);
        if (row == null) return;

        if (!Equals(grid.SelectedItem, row.Item)) return;

        s.PendingItem = row.Item;
    }

    private static void OnMouseMove(object sender, MouseEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        var s = GetState(grid);
        if (s.PendingItem == null) return;

        var p = e.GetPosition(grid);
        if (Math.Abs(p.X - s.DownPos.X) >= SystemParameters.MinimumHorizontalDragDistance ||
            Math.Abs(p.Y - s.DownPos.Y) >= SystemParameters.MinimumVerticalDragDistance)
        {
            s.PendingItem = null;
        }
    }

    private static void OnMouseUp(object sender, MouseButtonEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        var s = GetState(grid);
        if (s.PendingItem == null) return;

        s.Timer ??= new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(450) };

        s.Timer.Stop();
        s.Timer.Tick -= OnRenameTimerTick; // ★一旦外す
        s.Timer.Tick += OnRenameTimerTick; // ★付け直す
        s.Timer.Start();

        void OnRenameTimerTick(object? _, EventArgs __)
        {
            s.Timer!.Stop();
            s.Timer.Tick -= OnRenameTimerTick;

            if (Equals(grid.SelectedItem, s.PendingItem))
                RequestRename(grid);

            s.PendingItem = null;
        }
    }

    private static void OnLostFocus(object sender, KeyboardFocusChangedEventArgs e)
    {
        if (sender is not DataGrid grid) return;

        // フォーカスが DataGrid 内（例：DataGrid→TextBox）へ移動しただけなら閉じない
        if (e.NewFocus is DependencyObject nf && IsDescendantOf(nf, grid))
            return;

        // 本当にグリッド外へ出た時だけ確定
        CommitEdit(grid);
    }

    public static void RequestRename(DataGrid grid)
    {
        if (grid.SelectedItem == null) return;

        var s = GetState(grid);
        s.SuppressCommitOnce = true;

        CommitEdit(grid);

        var col = grid.Columns.FirstOrDefault(c =>
            c.SortMemberPath == GetRenameColumnSortMemberPath(grid));

        if (col == null) return;

        grid.CurrentCell = new DataGridCellInfo(grid.SelectedItem, col);
        grid.Focus();

        if (grid.BeginEdit())
            GetState(grid).IsRenaming = true;
    }

    private static void CommitEdit(DataGrid grid)
    {
        var s = GetState(grid);

        if (s.SuppressCommitOnce)
        {
            s.SuppressCommitOnce = false;
            return;
        }

        grid.CommitEdit(DataGridEditingUnit.Cell, true);
        grid.CommitEdit(DataGridEditingUnit.Row, true);
        s.IsRenaming = false;
    }


    private static void CancelEdit(DataGrid grid)
    {
        var s = GetState(grid);

        if (s.SuppressCommitOnce)
        {
            s.SuppressCommitOnce = false;
            return;
        }

        grid.CancelEdit(DataGridEditingUnit.Cell);
        grid.CancelEdit(DataGridEditingUnit.Row);
        s.IsRenaming = false;
    }

    private static void OnPreparingCellForEdit(object sender, DataGridPreparingCellForEditEventArgs e)
    {
        if (e.EditingElement is TextBox tb)
        {
            tb.Dispatcher.BeginInvoke(new Action(() =>
            {
                tb.Focus();
                SelectNameWithoutExtension(tb);
            }), DispatcherPriority.Input);
            return;
        }

        if (e.EditingElement is ContentPresenter cp)
        {
            cp.ApplyTemplate();

            var textBox = VisualTreeUtil.FindDescendant<TextBox>(cp);
            if (textBox != null)
            {
                textBox.Dispatcher.BeginInvoke(new Action(() =>
                {
                    textBox.Focus();
                    SelectNameWithoutExtension(textBox);
                }), DispatcherPriority.Input);
            }
        }
    }

    /// <summary>
    /// 子孫判定ヘルパー
    /// </summary>
    private static bool IsDescendantOf(DependencyObject? node, DependencyObject root)
    {
        while (node != null)
        {
            if (ReferenceEquals(node, root)) return true;

            // Visual優先
            var parent = VisualTreeHelper.GetParent(node);
            if (parent != null)
            {
                node = parent;
                continue;
            }

            // Visualが取れない時だけLogical
            node = LogicalTreeHelper.GetParent(node);
        }
        return false;
    }

    private static void SelectNameWithoutExtension(TextBox tb)
    {
        // バインディングが反映される前の瞬間があるので、フォーカス後に走らせるのが安全
        var text = tb.Text ?? string.Empty;

        // フォルダー（拡張子無し）や「.gitignore」みたいなドット始まりは全選択に寄せる
        // ※ Explorer はドット始まりファイルは全部選択寄りの挙動です
        if (text.Length == 0 || text[0] == '.')
        {
            tb.SelectAll();
            return;
        }

        var lastDot = text.LastIndexOf('.');
        if (lastDot <= 0 || lastDot >= text.Length - 1)
        {
            // ドット無し / 末尾ドット → 全選択
            tb.SelectAll();
            return;
        }

        // "name.ext" の "name" 部分だけ
        tb.Select(0, lastDot);
    }

}
