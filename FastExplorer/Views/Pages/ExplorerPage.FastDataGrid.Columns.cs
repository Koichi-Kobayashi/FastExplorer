#if FASTDATAGRID_DETAILS
using System.ComponentModel;
using System.Windows.Controls;
using System.Windows.Input;
using FastDataGrid;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private static bool TryZoomFastDetails(ExplorerViewModel model, ModifierKeys modifiers, int delta)
    {
        if (modifiers != ModifierKeys.Control || delta == 0) return false;
        model.ZoomFileList(Math.Sign(delta));
        return true;
    }

    private sealed partial class FastDetailsView
    {
        private int refreshDepth;
        private bool selectionChangedDuringRefresh;

        internal static string? SortMember(FastDataGridColumn column) => column.AutomationId switch
        {
            "name" => "Name",
            "modified" => "LastModified",
            "size" => "Size",
            "type" => nameof(FileSystemItem.Extension),
            "tags" => nameof(FileSystemItem.TagsText),
            "path" => nameof(FileSystemItem.FullPath),
            "original" => nameof(FileSystemItem.OriginalPath),
            "deleted" => nameof(FileSystemItem.DeletedDate),
            _ => null
        };

        private static void SetDetailsGridLines(FastGrid fastGrid, ExplorerViewModel model)
        {
            var visibility = model.DetailsGridLinesVisibility;
            fastGrid.GridLinesVisibility = visibility;
            fastGrid.ShowHeaderColumnSeparators = visibility is DataGridGridLinesVisibility.Vertical or DataGridGridLinesVisibility.All;
        }

        internal static void UpdateDetailsSortIndicator(FastGrid fastGrid, ExplorerViewModel model)
        {
            var column = fastGrid.Columns.FirstOrDefault(column => SortMember(column) == model.SortColumn);
            fastGrid.SetSortIndicator(column, column is null ? null : model.SortAscending
                ? ListSortDirection.Ascending : ListSortDirection.Descending);
        }

        private void SortDetailsColumn(object? sender, FastDataGridSortingEventArgs e)
        {
            // 一覧の実際の順序は FastExplorer が管理するため、グリッド側で二重にソートしない。
            e.Handled = true;
            if (tab is not { } target || SortMember(e.Column) is not { } member) return;
            grid?.Focus();
            target.ViewModel.SortByColumn(member);
        }

        private void ZoomDetailsByWheel(object sender, MouseWheelEventArgs e)
        {
            ++refreshInputRevision;
            if (tab is not null && TryZoomFastDetails(tab.ViewModel, Keyboard.Modifiers, e.Delta)) e.Handled = true;
        }

        private void ItemsViewRefreshing(object? sender, EventArgs e)
        {
            if (grid is not null && refreshDepth++ == 0) selectionChangedDuringRefresh = false;
        }

        private void ItemsViewRefreshed(object? sender, EventArgs e)
        {
            if (refreshDepth == 0 || --refreshDepth != 0 || !selectionChangedDuringRefresh ||
                grid is not { } fastGrid || rows is not { } source ||
                tab?.ViewModel is not { } model) return;

            // Reset 中は選択の一時的な消失を VM に送らず、更新済みの一覧で同じ項目を選び直す。
            var selected = model.SelectedItems;
            if (selected.Count == 0) return;
            var primary = model.SelectedItem is { } item ? source.IndexOf(item) : -1;
            refreshDepth++;
            try
            {
                if (selected.Count == 1)
                {
                    fastGrid.SelectedIndex = primary >= 0 ? primary : source.IndexOf(selected[0]);
                }
                else
                {
                    var indices = new List<int>();
                    if (selected.Count <= 8)
                    {
                        foreach (var selectedItem in selected)
                            if (source.IndexOf(selectedItem) is >= 0 and var index) indices.Add(index);
                    }
                    else
                    {
                        var expected = new HashSet<FileSystemItem>(selected, ReferenceEqualityComparer.Instance);
                        for (var index = 0; index < source.Count; index++)
                            if (expected.Contains(source[index])) indices.Add(index);
                    }
                    fastGrid.SetSelectedRows(indices, primary);
                }
            }
            finally { refreshDepth--; }
            SyncFastDetailsSelection();
        }
    }
}
#endif
