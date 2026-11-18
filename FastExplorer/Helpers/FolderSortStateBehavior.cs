using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Helpers;

/// <summary>一覧の並べ替え・再表示時に選択と操作位置を復元する。</summary>
public static class FolderSortStateBehavior
{
    public static readonly DependencyProperty EnabledProperty = DependencyProperty.RegisterAttached(
        "Enabled", typeof(bool), typeof(FolderSortStateBehavior), new PropertyMetadata(false, Changed));
    public static bool GetEnabled(DependencyObject target) => (bool)target.GetValue(EnabledProperty);
    public static void SetEnabled(DependencyObject target, bool value) => target.SetValue(EnabledProperty, value);
    private static readonly DependencyProperty StateProperty = DependencyProperty.RegisterAttached(
        "State", typeof(State), typeof(FolderSortStateBehavior));

    private static void Changed(DependencyObject target, DependencyPropertyChangedEventArgs e)
    {
        if (target is not ItemsControl list) return;
        if ((bool)e.NewValue)
        {
            list.Loaded += Loaded; list.Unloaded += Unloaded; list.DataContextChanged += ContextChanged;
            if (list.IsLoaded) Attach(list);
        }
        else
        {
            list.Loaded -= Loaded; list.Unloaded -= Unloaded; list.DataContextChanged -= ContextChanged;
            Detach(list);
        }
    }
    private static void Loaded(object sender, RoutedEventArgs e) => Attach((ItemsControl)sender);
    private static void Unloaded(object sender, RoutedEventArgs e) => Detach((ItemsControl)sender);
    private static void ContextChanged(object sender, DependencyPropertyChangedEventArgs e)
    {
        var list = (ItemsControl)sender; Detach(list); if (list.IsLoaded) Attach(list);
    }
    private static void Attach(ItemsControl list)
    {
        if (list.GetValue(StateProperty) == null && list.DataContext is ExplorerTab tab)
            list.SetValue(StateProperty, new State(list, tab.ViewModel));
    }
    private static void Detach(ItemsControl list)
    {
        (list.GetValue(StateProperty) as State)?.Dispose(); list.ClearValue(StateProperty);
    }

    internal static void InvalidateRestore(ItemsControl list)
    {
        if (list.GetValue(StateProperty) is State state) state.InvalidateRestore();
    }

    private sealed class State : IDisposable
    {
        private readonly ItemsControl _list;
        private readonly ExplorerViewModel _model;
        private Action? _restore;
        private DataGridCellInfo _cell;
        private object[] _selected = [];
        private int _inputRevision, _capturedInputRevision;
        private int _refreshDepth;
        private bool _disposed;
        private bool _hadKeyboardFocus;
        private bool _skipRestore;
        private bool _statusDeferred;
        internal State(ItemsControl list, ExplorerViewModel model)
        {
            _list = list; _model = model;
            model.ItemsViewRefreshing += CaptureRefresh;
            model.ItemsViewRefreshed += Restore;
            list.AddHandler(Keyboard.PreviewKeyDownEvent, new KeyEventHandler(InputChanged), true);
            list.AddHandler(Mouse.PreviewMouseDownEvent, new MouseButtonEventHandler(InputChanged), true);
        }
        internal void InvalidateRestore() => ++_inputRevision;
        private void InputChanged(object sender, InputEventArgs e) => InvalidateRestore();
        private System.Collections.IList? Selection => _list switch
        {
            DataGrid grid => grid.SelectedItems,
            ListBox list => list.SelectedItems,
            _ => null
        };
        private void CaptureRefresh(object? sender, EventArgs e)
        {
            // A refresh during Reset can observe a partially updated selection.
            // Keep the selection captured before the outermost notification.
            if (_refreshDepth++ != 0) return;
            if (_list.IsVisible && !_model.HasPendingSessionEdits && !_statusDeferred)
            {
                _model.BeginSelectionStatusUpdate();
                _statusDeferred = true;
            }
            Capture(sender, e);
        }

        private void Capture(object? sender, EventArgs e)
        {
            // Inline rename owns its reconciliation until native I/O and the
            // editor transaction complete (including a captured context menu).
            // The tab's hidden alternative view shares SelectedItem with the
            // visible view. It must not publish its own stale selection.
            _skipRestore = !_list.IsVisible || _model.HasPendingSessionEdits;
            if (_skipRestore) return;
            _selected = Selection?.Cast<object>().ToArray() ?? [];
            _hadKeyboardFocus = _list.IsKeyboardFocusWithin && Keyboard.FocusedElement is not (TextBoxBase or PasswordBox or ComboBox);
            // A newer snapshot supersedes any earlier restoration still queued.
            _capturedInputRevision = ++_inputRevision;
            _cell = _list is DataGrid grid ? grid.CurrentCell : default;
            _restore = FileListDirectionalNavigation.CaptureSort(_list);
            if (_list.IsKeyboardFocusWithin && Keyboard.FocusedElement is not (TextBoxBase or PasswordBox or ComboBox))
                Keyboard.Focus(_list);
        }
        private void Restore(object? sender, EventArgs e)
        {
            if (_refreshDepth == 0 || --_refreshDepth != 0 || _skipRestore) return;
            bool statusDeferred = _statusDeferred;
            _statusDeferred = false;
            var restore = _restore; var cell = _cell; var selected = _selected;
            bool hadKeyboardFocus = _hadKeyboardFocus;
            int inputRevision = _capturedInputRevision;
            _list.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
            {
                try
                {
                    if (_disposed || !_list.IsVisible || inputRevision != _inputRevision || _model.HasPendingSessionEdits ||
                        _list.DataContext is not ExplorerTab tab || tab.ViewModel != _model) return;
                    if (!statusDeferred)
                    {
                        _model.BeginSelectionStatusUpdate();
                        statusDeferred = true;
                    }
                    // Reset disconnects the focused virtualized cell. Restore only
                    // the list's own operation cursor after WPF focus reevaluation.
                    if (hadKeyboardFocus && (Keyboard.FocusedElement is null or Window) &&
                        Window.GetWindow(_list)?.IsActive == true) Keyboard.Focus(_list);
                    if (_list is DataGrid grid && cell.IsValid && grid.Items.Contains(cell.Item) &&
                        !(_list.IsKeyboardFocusWithin && Keyboard.FocusedElement is TextBoxBase or PasswordBox or ComboBox))
                        grid.CurrentCell = cell;
                    restore?.Invoke();
                    // WPFのセル再フォーカスは複数選択を単一選択へ変える場合がある。
                    // 行の同一性を保ったまま、並べ替え前の選択集合を最後に復元する。
                    if (Selection is { } selection)
                    {
                        var retained = selected.Where(_list.Items.Contains).ToArray();
                        if (!selection.Cast<object>().ToHashSet().SetEquals(retained))
                        {
                            selection.Clear();
                            foreach (var item in retained) selection.Add(item);
                        }
                    }
                }
                finally
                {
                    if (statusDeferred) _model.EndSelectionStatusUpdate();
                }
            }));
        }
        public void Dispose()
        {
            _disposed = true;
            if (_statusDeferred) _model.EndSelectionStatusUpdate();
            _statusDeferred = false;
            _model.ItemsViewRefreshing -= CaptureRefresh; _model.ItemsViewRefreshed -= Restore;
            _list.RemoveHandler(Keyboard.PreviewKeyDownEvent, new KeyEventHandler(InputChanged));
            _list.RemoveHandler(Mouse.PreviewMouseDownEvent, new MouseButtonEventHandler(InputChanged));
        }
    }
}
