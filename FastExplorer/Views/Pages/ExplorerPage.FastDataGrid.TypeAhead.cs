#if FASTDATAGRID_DETAILS
using System.Diagnostics;
using System.Globalization;
using System.Windows.Input;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private void HostWindow_PreviewDetailsTextInput(object sender, TextCompositionEventArgs e)
    {
        if (!FastDetailsView.IsTypeAheadText(e.Text) || SelectedNavigationTab is not { } tab ||
            Keyboard.FocusedElement is not DependencyObject focus) return;

        // タブの矢印操作ではサイドタブにフォーカスを残し、文字入力で詳細一覧に移す。
        if (!ReferenceEquals(focus, sender) &&
            (focus is not System.Windows.Controls.ListBoxItem { IsSelected: true } row ||
             VirtualTreeUtil.FindAncestor<SideTabStrip>(row)?.GetTabRow(row) != row ||
             !ReferenceEquals(row.DataContext, tab))) return;

        if (FindNavigationList(tab) is FastGrid { RowCount: > 0 } fastGrid &&
            _fastDetailsViews.TryGetValue(fastGrid, out var details) && fastGrid.Focus())
            details.SearchByTyping(fastGrid, e);
    }

    private sealed partial class FastDetailsView
    {
        private string searchPrefix = string.Empty;
        private long lastSearchInput;

        internal static bool IsTypeAheadText(string text) => !string.IsNullOrEmpty(text) && !char.IsControl(text[0]);

        internal void SearchByTyping(object sender, TextCompositionEventArgs e)
        {
            if (sender is not FastGrid fastGrid || rename is not null || !IsTypeAheadText(e.Text)) return;
            ++refreshInputRevision;
            CancelNewItemRename();
            if (Stopwatch.GetElapsedTime(lastSearchInput) >= TimeSpan.FromSeconds(1)) ResetTypeAhead();

            bool cycle = searchPrefix.Equals(e.Text, StringComparison.OrdinalIgnoreCase);
            if (!cycle) searchPrefix += e.Text;
            lastSearchInput = Stopwatch.GetTimestamp();
            SelectPrefixMatch(fastGrid, cycle ? fastGrid.SelectedIndex + 1 : 0);
            e.Handled = true;
        }

        private void UpdateTypeAheadAfterKey(Key key)
        {
            if (key != Key.Back || searchPrefix.Length == 0 ||
                Stopwatch.GetElapsedTime(lastSearchInput) >= TimeSpan.FromSeconds(1))
            {
                ResetTypeAhead();
                return;
            }

            // 変換済みの文字列も、サロゲートペアや結合文字の途中で切らない。
            int[] elements = StringInfo.ParseCombiningCharacters(searchPrefix);
            searchPrefix = searchPrefix[..elements[^1]];
            lastSearchInput = Stopwatch.GetTimestamp();
            if (searchPrefix.Length > 0 && grid is { } fastGrid) SelectPrefixMatch(fastGrid, 0);
        }

        private void SelectPrefixMatch(FastGrid fastGrid, int start)
        {
            if (rows is not { Count: > 0 } source) return;

            // 現在の表示順で探し、最初の一致で止める。選択候補の全件リストは作らない。
            int index = start < source.Count ? start : 0;
            for (int examined = 0; examined < source.Count; examined++)
            {
                var item = source[index];
                if (item.Name.StartsWith(searchPrefix, StringComparison.OrdinalIgnoreCase))
                {
                    fastGrid.SelectedIndex = index;
                    if (fastGrid.SelectedIndex == index && ReferenceEquals(fastGrid.SelectedItem, item))
                        fastGrid.ScrollIntoView(index);
                    return;
                }
                if (++index == source.Count) index = 0;
            }
        }

        private void ResetTypeAheadOnFocusLoss(object sender, KeyboardFocusChangedEventArgs e) => ResetTypeAhead();

        private void ResetTypeAhead()
        {
            searchPrefix = string.Empty;
            lastSearchInput = 0;
        }
    }
}
#endif
