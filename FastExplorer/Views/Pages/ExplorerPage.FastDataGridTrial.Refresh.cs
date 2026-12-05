#if FASTDATAGRID_TRIAL
using FastExplorer.ViewModels.Pages;
using TrialGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private sealed partial class DetailsGridTrial
    {
        internal void InvalidateRefreshViewport() => ++refreshInputRevision;

        internal Task RefreshWithViewportAsync()
        {
            if (grid is not { } trial || rows is not { } source || tab?.ViewModel is not { } model)
                return Task.CompletedTask;
            // 連続した F5 は VM の同じ更新を待つため、最初に取得した画面の状態を使う。
            if (refreshWithViewport is { IsCompleted: false } pending) return pending;
            return refreshWithViewport = RefreshWithViewportCoreAsync(trial, source, model);
        }

        private async Task RefreshWithViewportCoreAsync(TrialGrid trial, IndexedFileView source, ExplorerViewModel model)
        {
            int input = refreshInputRevision;
            int folder = model.FolderPathRevision;
            double vertical = trial.VerticalOffset;
            double horizontal = trial.HorizontalOffset;
            var identity = trial.RowAutomationIdSelector!;
            var selected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in trial.SelectedItems)
                if (identity(item) is { } id) selected.Add(id);
            var primary = identity(trial.SelectedItem);

            var refresh = model.Refresh(showProgressRing: true);
            int navigation = model.NavigationRequestVersion;
            await refresh;
            if (input != refreshInputRevision || folder != model.FolderPathRevision ||
                navigation != model.NavigationRequestVersion || !ReferenceEquals(grid, trial) ||
                !ReferenceEquals(rows, source) || !trial.IsVisible) return;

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
                trial.SetSelectedRows(indices, primaryIndex);
            }
            trial.ScrollToOffsets(horizontal, vertical);
        }
    }
}
#endif
