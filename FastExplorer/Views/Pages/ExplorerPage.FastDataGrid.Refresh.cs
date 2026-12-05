#if FASTDATAGRID_DETAILS
using FastExplorer.ViewModels.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private sealed partial class FastDetailsView
    {
        internal void InvalidateRefreshViewport() => ++refreshInputRevision;

        internal Task RefreshWithViewportAsync()
        {
            if (grid is not { } fastGrid || rows is not { } source || tab?.ViewModel is not { } model)
                return Task.CompletedTask;
            // 連続した F5 は VM の同じ更新を待つため、最初に取得した画面の状態を使う。
            if (refreshWithViewport is { IsCompleted: false } pending) return pending;
            return refreshWithViewport = RefreshWithViewportCoreAsync(fastGrid, source, model);
        }

        private async Task RefreshWithViewportCoreAsync(FastGrid fastGrid, IndexedFileView source, ExplorerViewModel model)
        {
            int input = refreshInputRevision;
            int folder = model.FolderPathRevision;
            double vertical = fastGrid.VerticalOffset;
            double horizontal = fastGrid.HorizontalOffset;
            var identity = fastGrid.RowAutomationIdSelector!;
            var selected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in fastGrid.SelectedItems)
                if (identity(item) is { } id) selected.Add(id);
            var primary = identity(fastGrid.SelectedItem);

            var refresh = model.Refresh(showProgressRing: true);
            int navigation = model.NavigationRequestVersion;
            await refresh;
            if (input != refreshInputRevision || folder != model.FolderPathRevision ||
                navigation != model.NavigationRequestVersion || !ReferenceEquals(grid, fastGrid) ||
                !ReferenceEquals(rows, source) || !fastGrid.IsVisible) return;

            // 更新でモデルのインスタンスが入れ替わっても、同じパスの項目を選び直す。
            // ごみ箱では削除日時もキーに含め、同じ元パスからの別項目を区別する。
            if (selected.Count > 0)
            {
                var indices = new List<int>(selected.Count);
                int primaryIndex = -1;
                for (int index = 0; index < source.Count && indices.Count < selected.Count; index++)
                {
                    if (identity(source[index]) is not { } id || !selected.Contains(id)) continue;
                    indices.Add(index);
                    if (string.Equals(id, primary, StringComparison.OrdinalIgnoreCase)) primaryIndex = index;
                }
                fastGrid.SetSelectedRows(indices, primaryIndex);
            }
            fastGrid.ScrollToOffsets(horizontal, vertical);
        }
    }
}
#endif
