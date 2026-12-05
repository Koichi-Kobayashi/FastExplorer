#if FASTDATAGRID_DETAILS
using System.IO;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private static int HitDetailsFileName(FastGrid fastGrid, Point position) =>
        fastGrid.HitTestCell(position) is { Row: >= 0 } hit && fastGrid.Columns[hit.Column].AutomationId == "name"
            ? hit.Row : -1;

    private static string? GetDetailsDropDestination(FastGrid fastGrid, IReadOnlyList<FileSystemItem> source,
        ExplorerViewModel model, Point position)
    {
        if (model.IsNetworkContainer || model.IsRecycleBinView || !fastGrid.IsBodyPoint(position) ||
            fastGrid.HitTestGroupHeader(position) >= 0) return null;
        var row = HitDetailsFileName(fastGrid, position);
        if (row >= 0 && source[row].IsDirectory) return source[row].FullPath;
        return model.IsTagView ? null : model.CurrentPath;
    }

    private static IDataObject? BuildDetailsDragPayload(FastGrid fastGrid, ExplorerViewModel model,
        IReadOnlyList<FileSystemItem> source, int row)
    {
        System.Collections.IList items = fastGrid.IsRowSelected(row)
            ? fastGrid.SelectedItems.ToArray()
            : new[] { source[row] };
        if (model.IsNetworkContainer) return null;
        if (!model.IsRecycleBinView) return model.BuildDragPayload(items);
        // ごみ箱からのドラッグには Shell のデータを使い、元のパスとして扱わない。
        var service = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
        return service?.CreateShellDataObjectForRecycleBinItems(items.OfType<FileSystemItem>().ToArray());
    }

    private sealed partial class FastDetailsView
    {
        private (Point Origin, FileSystemItem Item, bool DeferSelection)? fileDragPress;
        private IDataObject? dropData;
        private string? dropSource;

        private void AttachFileDrag(FastGrid fastGrid)
        {
            fastGrid.AllowDrop = true;
            fastGrid.PreviewMouseMove += FileDragMouseMove;
            fastGrid.PreviewMouseLeftButtonUp += FileDragMouseUp;
            fastGrid.LostMouseCapture += FileDragCaptureLost;
            fastGrid.DragEnter += DetailsDragEnter;
            fastGrid.DragOver += DetailsDragOver;
            fastGrid.DragLeave += DetailsDragLeave;
            fastGrid.Drop += DetailsDrop;
        }

        private void DetachFileDrag(FastGrid fastGrid)
        {
            ClearFileDragPress(fastGrid);
            if (dropData is not null || ReferenceEquals(page._dataGridDragLeave?.Grid, fastGrid))
                page.ClearDataGridDragFeedback();
            dropData = null;
            dropSource = null;
            fastGrid.PreviewMouseMove -= FileDragMouseMove;
            fastGrid.PreviewMouseLeftButtonUp -= FileDragMouseUp;
            fastGrid.LostMouseCapture -= FileDragCaptureLost;
            fastGrid.DragEnter -= DetailsDragEnter;
            fastGrid.DragOver -= DetailsDragOver;
            fastGrid.DragLeave -= DetailsDragLeave;
            fastGrid.Drop -= DetailsDrop;
        }

        private void BeginFileDragPress(MouseButtonEventArgs e)
        {
            if (grid is not { } fastGrid || rows is not { } source || tab?.ViewModel.IsNetworkContainer != false) return;
            var point = e.GetPosition(fastGrid);
            var row = HitDetailsFileName(fastGrid, point);
            if (row < 0 || !fastGrid.CaptureMouse()) return;

            // 選択済みの名前を押しただけでは複数選択を解除しない。クリックで終わったときだけ絞り込む。
            var defer = Keyboard.Modifiers == ModifierKeys.None && fastGrid.SelectedItems.Count > 1 && fastGrid.IsRowSelected(row);
            fileDragPress = (point, source[row], defer);
            if (!defer) return;
            fastGrid.Focus();
            e.Handled = true;
        }

        private void FileDragMouseUp(object sender, MouseButtonEventArgs e)
        {
            if (sender is not FastGrid fastGrid || fileDragPress is not { } press) return;
            ClearFileDragPress(fastGrid);
            if (!press.DeferSelection || rows is not { } source) return;
            var row = HitDetailsFileName(fastGrid, e.GetPosition(fastGrid));
            if (row >= 0 && ReferenceEquals(source[row], press.Item)) fastGrid.SetSelectedRows([row], row);
            e.Handled = true;
        }

        private void FileDragMouseMove(object sender, MouseEventArgs e)
        {
            if (sender is not FastGrid fastGrid || fileDragPress is not { } press) return;
            if (e.LeftButton != MouseButtonState.Pressed)
            {
                ClearFileDragPress(fastGrid);
                return;
            }

            var point = e.GetPosition(fastGrid);
            if (Math.Abs(point.X - press.Origin.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(point.Y - press.Origin.Y) < SystemParameters.MinimumVerticalDragDistance) return;

            ClearFileDragPress(fastGrid);
            e.Handled = true;
            if (!ReferenceEquals(grid, fastGrid) || rows is not { } source || tab is not { } target) return;
            var model = target.ViewModel;
            var row = source.IndexOf(press.Item);
            if (row < 0 || BuildDetailsDragPayload(fastGrid, model, source, row) is not { } data) return;
            try { DragDrop.DoDragDrop(fastGrid, data, DragDropEffects.Copy | DragDropEffects.Move); }
            finally { page.ClearDataGridDragFeedback(); }
            if (model.IsRecycleBinView) _ = RefreshRecycleBinAfterDragAsync(target);
        }

        private void ClearFileDragPress(FastGrid fastGrid)
        {
            if (fileDragPress is null) return;
            fileDragPress = null;
            if (fastGrid.IsMouseCaptured) fastGrid.ReleaseMouseCapture();
        }

        private void FileDragCaptureLost(object sender, MouseEventArgs e)
        {
            if (sender is FastGrid { IsMouseCaptured: false }) fileDragPress = null;
        }

        private void DetailsDragEnter(object sender, DragEventArgs e)
        {
            page.FileDataGrid_DragEnter(sender, e);
            DetailsDragOver(sender, e);
        }

        private void DetailsDragOver(object sender, DragEventArgs e)
        {
            e.Handled = true;
            e.Effects = DragDropEffects.None;
            if (sender is not FastGrid fastGrid || rows is not { } source || tab?.ViewModel is not { } model)
                return;

            // OLE が同じデータを繰り返し通知しても、選択全件のパスは初回だけ読み取る。
            if (!ReferenceEquals(dropData, e.Data))
            {
                dropData = e.Data;
                dropSource = FileDropInput.HasFiles(e.Data) ? FileDropInput.GetPaths(e.Data).FirstOrDefault() : null;
            }
            var point = e.GetPosition(fastGrid);
            var destination = GetDetailsDropDestination(fastGrid, source, model, point);
            if (string.IsNullOrEmpty(destination) || dropSource is not { } firstPath || !Path.IsPathFullyQualified(firstPath))
            {
                page.HideDragDropTextPopup();
                return;
            }

            e.Effects = FileDropInput.GetEffect(firstPath, destination, e.KeyStates, e.AllowedEffects);
            if (e.Effects == DragDropEffects.None || ExplorerPageViewModel.IsNoOpDrop(firstPath, destination))
                page.HideDragDropTextPopup();
            else
                page.ShowFileDropDestination(destination, e.Effects == DragDropEffects.Copy, fastGrid.PointToScreen(point));
        }

        private void DetailsDragLeave(object sender, DragEventArgs e)
        {
            dropData = null;
            dropSource = null;
            page.FileDataGrid_DragLeave(sender, e);
        }

        private async void DetailsDrop(object sender, DragEventArgs e)
        {
            dropData = null;
            dropSource = null;
            page.ClearDataGridDragFeedback();
            e.Handled = true;
            e.Effects = DragDropEffects.None;
            if (!FileDropInput.HasFiles(e.Data) || sender is not FastGrid fastGrid || rows is not { } source ||
                tab?.ViewModel is not { } model ||
                GetDetailsDropDestination(fastGrid, source, model, e.GetPosition(fastGrid)) is not { Length: > 0 } destination)
                return;

            var operation = page.DropFileItemsAsync(e.Data, destination, e.KeyStates, e.AllowedEffects, out var reportedEffect);
            e.Effects = reportedEffect;
            await operation;
        }
    }
}
#endif
