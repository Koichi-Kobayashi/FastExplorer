#nullable enable
using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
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

    public static void SetIsEnabled(DependencyObject d, bool v) => d.SetValue(IsEnabledProperty, v);
    public static bool GetIsEnabled(DependencyObject d) => (bool)d.GetValue(IsEnabledProperty);

    /// <summary>リネーム対象列を識別する SortMemberPath（例: "Name"）</summary>
    public static readonly DependencyProperty RenameColumnSortMemberPathProperty =
        DependencyProperty.RegisterAttached(
            "RenameColumnSortMemberPath",
            typeof(string),
            typeof(DataGridEditGuardBehavior),
            new PropertyMetadata("Name"));

    public static void SetRenameColumnSortMemberPath(DependencyObject d, string v) => d.SetValue(RenameColumnSortMemberPathProperty, v);
    public static string GetRenameColumnSortMemberPath(DependencyObject d) => (string)d.GetValue(RenameColumnSortMemberPathProperty);

    /// <summary>シングルクリックでの遅延リネーム有効</summary>
    public static readonly DependencyProperty EnableSingleClickRenameProperty =
        DependencyProperty.RegisterAttached(
            "EnableSingleClickRename",
            typeof(bool),
            typeof(DataGridEditGuardBehavior),
            new PropertyMetadata(true));

    public static void SetEnableSingleClickRename(DependencyObject d, bool v) => d.SetValue(EnableSingleClickRenameProperty, v);
    public static bool GetEnableSingleClickRename(DependencyObject d) => (bool)d.GetValue(EnableSingleClickRenameProperty);

    /// <summary>遅延(ms)</summary>
    public static readonly DependencyProperty SingleClickRenameDelayMsProperty =
        DependencyProperty.RegisterAttached(
            "SingleClickRenameDelayMs",
            typeof(int),
            typeof(DataGridEditGuardBehavior),
            new PropertyMetadata(450));

    public static void SetSingleClickRenameDelayMs(DependencyObject d, int v) => d.SetValue(SingleClickRenameDelayMsProperty, v);
    public static int GetSingleClickRenameDelayMs(DependencyObject d) => (int)d.GetValue(SingleClickRenameDelayMsProperty);

    private sealed class State
    {
        public bool AllowNextBeginEdit;
        public DispatcherTimer? RenameTimer;
        public object? PendingItem;
        public bool PointerMoved; // クリック後にドラッグ/矩形選択っぽく動いたらキャンセル
        public Point DownPos;
    }

    private static readonly DependencyProperty StateProperty =
        DependencyProperty.RegisterAttached("State", typeof(State), typeof(DataGridEditGuardBehavior), new PropertyMetadata(null));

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
            grid.BeginningEdit += OnBeginningEdit;

            // ダブルクリックで勝手に編集に入る経路を潰す
            grid.PreviewMouseDoubleClick += OnPreviewMouseDoubleClick;

            // F2 を確実に拾う（DataGrid がフォーカス持ってなくても Preview で取る）
            grid.PreviewKeyDown += OnPreviewKeyDown;

            // シングルクリック遅延リネーム
            grid.PreviewMouseLeftButtonDown += OnPreviewMouseLeftButtonDown;
            grid.PreviewMouseMove += OnPreviewMouseMove;
            grid.PreviewMouseLeftButtonUp += OnPreviewMouseLeftButtonUp;

            grid.LostKeyboardFocus += OnLostKeyboardFocusCancel;
            grid.PreparingCellForEdit += OnPreparingCellForEdit;
        }
        else
        {
            grid.BeginningEdit -= OnBeginningEdit;
            grid.PreviewMouseDoubleClick -= OnPreviewMouseDoubleClick;
            grid.PreviewKeyDown -= OnPreviewKeyDown;

            grid.PreviewMouseLeftButtonDown -= OnPreviewMouseLeftButtonDown;
            grid.PreviewMouseMove -= OnPreviewMouseMove;
            grid.PreviewMouseLeftButtonUp -= OnPreviewMouseLeftButtonUp;

            grid.LostKeyboardFocus -= OnLostKeyboardFocusCancel;
            grid.PreparingCellForEdit -= OnPreparingCellForEdit;

            CancelRenameTimer(grid);
        }
    }

    private static void OnPreviewMouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        GetState(grid).AllowNextBeginEdit = false;
        // ここでは Handled にしない（あなたの「開く」実装に委ねる）
    }

    private static void OnBeginningEdit(object sender, DataGridBeginningEditEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        var s = GetState(grid);

        // “明示的リネーム要求”以外は全部キャンセル
        if (!s.AllowNextBeginEdit)
        {
            e.Cancel = true;
            return;
        }

        // リネーム列以外は編集させない
        var key = GetRenameColumnSortMemberPath(grid);
        if (!string.IsNullOrWhiteSpace(key))
        {
            if (!string.Equals(e.Column?.SortMemberPath, key, StringComparison.Ordinal))
            {
                e.Cancel = true;
                s.AllowNextBeginEdit = false;
                return;
            }
        }

        // 一回許可したら即閉じる
        s.AllowNextBeginEdit = false;
    }

    private static void OnPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (sender is not DataGrid grid) return;

        if (e.Key == Key.F2)
        {
            CancelRenameTimer(grid);
            RequestRename(grid);
            e.Handled = true;
        }
        else if (e.Key == Key.Escape)
        {
            CancelRenameTimer(grid);
        }
    }

    // ---------- single click rename ----------
    private static void OnPreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        if (!GetEnableSingleClickRename(grid)) return;

        CancelRenameTimer(grid);

        var s = GetState(grid);
        s.PointerMoved = false;
        s.DownPos = e.GetPosition(grid);

        // 行の上か？
        var row = FindAncestor<DataGridRow>(e.OriginalSource as DependencyObject);
        if (row == null) return;

        // 「すでに選択されている行」をクリックした時だけ予約（Explorer っぽい挙動）
        var item = row.Item;
        if (!Equals(grid.SelectedItem, item)) return;

        s.PendingItem = item;
    }

    private static void OnPreviewMouseMove(object sender, MouseEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        var s = GetState(grid);
        if (s.PendingItem == null) return;

        var p = e.GetPosition(grid);
        if (Math.Abs(p.X - s.DownPos.X) >= SystemParameters.MinimumHorizontalDragDistance ||
            Math.Abs(p.Y - s.DownPos.Y) >= SystemParameters.MinimumVerticalDragDistance)
        {
            s.PointerMoved = true;
            CancelRenameTimer(grid);
        }
    }

    private static void OnPreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        if (!GetEnableSingleClickRename(grid)) return;

        var s = GetState(grid);
        if (s.PendingItem == null) return;

        // ドラッグ/矩形選択っぽかったらやらない
        if (s.PointerMoved)
        {
            s.PendingItem = null;
            return;
        }

        var delay = Math.Max(0, GetSingleClickRenameDelayMs(grid));

        // タイマーで遅延開始（この間にダブルクリック/別クリック/スクロールが来たら Cancel）
        s.RenameTimer ??= new DispatcherTimer(DispatcherPriority.Input);
        s.RenameTimer.Interval = TimeSpan.FromMilliseconds(delay);
        s.RenameTimer.Tick -= RenameTimer_Tick;
        s.RenameTimer.Tick += RenameTimer_Tick;
        s.RenameTimer.Stop();
        s.RenameTimer.Start();

        void RenameTimer_Tick(object? _, EventArgs __)
        {
            s.RenameTimer!.Stop();

            // まだ同じ選択アイテムなら開始
            if (Equals(grid.SelectedItem, s.PendingItem))
            {
                RequestRename(grid);
            }

            s.PendingItem = null;
        }
    }

    private static void OnLostKeyboardFocusCancel(object sender, KeyboardFocusChangedEventArgs e)
    {
        if (sender is not DataGrid grid) return;
        CancelRenameTimer(grid);
    }

    private static void CancelRenameTimer(DataGrid grid)
    {
        var s = GetState(grid);
        if (s.RenameTimer != null)
            s.RenameTimer.Stop();
        s.PendingItem = null;
    }

    private static void OnPreparingCellForEdit(object sender, DataGridPreparingCellForEditEventArgs e)
    {
        // TextBox を探してフォーカス
        if (e.EditingElement is TextBox tb)
        {
            tb.Focus();
            tb.SelectAll();
        }
        else if (e.EditingElement is ContentPresenter cp)
        {
            cp.ApplyTemplate();
            var tb2 = FindDescendant<TextBox>(cp);
            if (tb2 != null)
            {
                tb2.Focus();
                tb2.SelectAll();
            }
        }
    }

    // ---------- public entry ----------
    public static void RequestRename(DataGrid grid)
    {
        if (grid.SelectedItem == null) return;

        // ★ここが一番多い原因：IsReadOnly が立っている
        if (grid.IsReadOnly) return;

        var key = GetRenameColumnSortMemberPath(grid);

        var col =
            grid.Columns.FirstOrDefault(c => string.Equals(c.SortMemberPath, key, StringComparison.Ordinal))
            ?? grid.Columns.FirstOrDefault();

        if (col == null) return;
        if (col.IsReadOnly) return;

        var s = GetState(grid);
        s.AllowNextBeginEdit = true;

        grid.CurrentCell = new DataGridCellInfo(grid.SelectedItem, col);

        grid.Dispatcher.InvokeAsync(() =>
        {
            grid.Focus();
            grid.ScrollIntoView(grid.SelectedItem, col);

            // Commit/Cancel が残ってると BeginEdit が通らないことがあるので安全策
            grid.CommitEdit(DataGridEditingUnit.Row, true);
            grid.CancelEdit(DataGridEditingUnit.Row);

            grid.BeginEdit();
        }, DispatcherPriority.Input);
    }

    private static T? FindAncestor<T>(DependencyObject? current) where T : DependencyObject
    {
        while (current != null)
        {
            if (current is T t) return t;
            current = System.Windows.Media.VisualTreeHelper.GetParent(current);
        }
        return null;
    }
    private static T? FindDescendant<T>(DependencyObject root) where T : DependencyObject
    {
        for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var c = System.Windows.Media.VisualTreeHelper.GetChild(root, i);
            if (c is T t) return t;
            var r = FindDescendant<T>(c);
            if (r != null) return r;
        }
        return null;
    }
}
