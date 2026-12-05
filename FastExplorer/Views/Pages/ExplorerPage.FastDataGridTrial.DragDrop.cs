#if FASTDATAGRID_TRIAL
using System.IO;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using TrialGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private static int HitTrialFileName(TrialGrid trial, Point position) =>
        trial.HitTestCell(position) is { Row: >= 0 } hit && trial.Columns[hit.Column].AutomationId == "name"
            ? hit.Row : -1;

    private static string? GetTrialDropDestination(TrialGrid trial, IReadOnlyList<FileSystemItem> source,
        ExplorerViewModel model, Point position)
    {
        if (model.IsNetworkContainer || model.IsRecycleBinView || !trial.IsBodyPoint(position) ||
            trial.HitTestGroupHeader(position) >= 0) return null;
        var row = HitTrialFileName(trial, position);
        if (row >= 0 && source[row].IsDirectory) return source[row].FullPath;
        return model.IsTagView ? null : model.CurrentPath;
    }

    private static IDataObject? BuildTrialDragPayload(TrialGrid trial, ExplorerViewModel model,
        IReadOnlyList<FileSystemItem> source, int row)
    {
        System.Collections.IList items = trial.IsRowSelected(row)
            ? trial.SelectedItems.ToArray()
            : new[] { source[row] };
        if (model.IsNetworkContainer) return null;
        if (!model.IsRecycleBinView) return model.BuildDragPayload(items);
        // ごみ箱からのドラッグには Shell のデータを使い、元のパスとして扱わない。
        var service = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
        return service?.CreateShellDataObjectForRecycleBinItems(items.OfType<FileSystemItem>().ToArray());
    }

    private sealed partial class DetailsGridTrial
    {
        private (Point Origin, FileSystemItem Item, bool DeferSelection)? fileDragPress;
        private IDataObject? trialDropData;
        private string? trialDropSource;

        private void AttachFileDrag(TrialGrid trial)
        {
            trial.AllowDrop = true;
            trial.PreviewMouseMove += FileDragMouseMove;
            trial.PreviewMouseLeftButtonUp += FileDragMouseUp;
            trial.LostMouseCapture += FileDragCaptureLost;
            trial.DragEnter += TrialDragEnter;
            trial.DragOver += TrialDragOver;
            trial.DragLeave += TrialDragLeave;
            trial.Drop += TrialDrop;
        }

        private void DetachFileDrag(TrialGrid trial)
        {
            ClearFileDragPress(trial);
            if (trialDropData is not null || ReferenceEquals(page._dataGridDragLeave?.Grid, trial))
                page.ClearDataGridDragFeedback();
            trialDropData = null;
            trialDropSource = null;
            trial.PreviewMouseMove -= FileDragMouseMove;
            trial.PreviewMouseLeftButtonUp -= FileDragMouseUp;
            trial.LostMouseCapture -= FileDragCaptureLost;
            trial.DragEnter -= TrialDragEnter;
            trial.DragOver -= TrialDragOver;
            trial.DragLeave -= TrialDragLeave;
            trial.Drop -= TrialDrop;
        }

        private void BeginFileDragPress(MouseButtonEventArgs e)
        {
            if (grid is not { } trial || rows is not { } source || tab?.ViewModel.IsNetworkContainer != false) return;
            var point = e.GetPosition(trial);
            var row = HitTrialFileName(trial, point);
            if (row < 0 || !trial.CaptureMouse()) return;

            // 選択済みの名前を押しただけでは複数選択を解除しない。クリックで終わったときだけ絞り込む。
            var defer = Keyboard.Modifiers == ModifierKeys.None && trial.SelectedItems.Count > 1 && trial.IsRowSelected(row);
            fileDragPress = (point, source[row], defer);
            if (!defer) return;
            trial.Focus();
            e.Handled = true;
        }

        private void FileDragMouseUp(object sender, MouseButtonEventArgs e)
        {
            if (sender is not TrialGrid trial || fileDragPress is not { } press) return;
            ClearFileDragPress(trial);
            if (!press.DeferSelection || rows is not { } source) return;
            var row = HitTrialFileName(trial, e.GetPosition(trial));
            if (row >= 0 && ReferenceEquals(source[row], press.Item)) trial.SetSelectedRows([row], row);
            e.Handled = true;
        }

        private void FileDragMouseMove(object sender, MouseEventArgs e)
        {
            if (sender is not TrialGrid trial || fileDragPress is not { } press) return;
            if (e.LeftButton != MouseButtonState.Pressed)
            {
                ClearFileDragPress(trial);
                return;
            }

            var point = e.GetPosition(trial);
            if (Math.Abs(point.X - press.Origin.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(point.Y - press.Origin.Y) < SystemParameters.MinimumVerticalDragDistance) return;

            ClearFileDragPress(trial);
            e.Handled = true;
            if (!ReferenceEquals(grid, trial) || rows is not { } source || tab is not { } target) return;
            var model = target.ViewModel;
            var row = source.IndexOf(press.Item);
            if (row < 0 || BuildTrialDragPayload(trial, model, source, row) is not { } data) return;
            try { DragDrop.DoDragDrop(trial, data, DragDropEffects.Copy | DragDropEffects.Move); }
            finally { page.ClearDataGridDragFeedback(); }
            if (model.IsRecycleBinView) _ = RefreshRecycleBinAfterDragAsync(target);
        }

        private void ClearFileDragPress(TrialGrid trial)
        {
            if (fileDragPress is null) return;
            fileDragPress = null;
            if (trial.IsMouseCaptured) trial.ReleaseMouseCapture();
        }

        private void FileDragCaptureLost(object sender, MouseEventArgs e)
        {
            if (sender is TrialGrid { IsMouseCaptured: false }) fileDragPress = null;
        }

        private void TrialDragEnter(object sender, DragEventArgs e)
        {
            page.FileDataGrid_DragEnter(sender, e);
            TrialDragOver(sender, e);
        }

        private void TrialDragOver(object sender, DragEventArgs e)
        {
            e.Handled = true;
            e.Effects = DragDropEffects.None;
            if (sender is not TrialGrid trial || rows is not { } source || tab?.ViewModel is not { } model)
                return;

            // OLE が同じデータを繰り返し通知しても、選択全件のパスは初回だけ読み取る。
            if (!ReferenceEquals(trialDropData, e.Data))
            {
                trialDropData = e.Data;
                trialDropSource = FileDropInput.HasFiles(e.Data) ? FileDropInput.GetPaths(e.Data).FirstOrDefault() : null;
            }
            var point = e.GetPosition(trial);
            var destination = GetTrialDropDestination(trial, source, model, point);
            if (string.IsNullOrEmpty(destination) || trialDropSource is not { } firstPath || !Path.IsPathFullyQualified(firstPath))
            {
                page.HideDragDropTextPopup();
                return;
            }

            e.Effects = FileDropInput.GetEffect(firstPath, destination, e.KeyStates, e.AllowedEffects);
            if (e.Effects == DragDropEffects.None || ExplorerPageViewModel.IsNoOpDrop(firstPath, destination))
                page.HideDragDropTextPopup();
            else
                page.ShowFileDropDestination(destination, e.Effects == DragDropEffects.Copy, trial.PointToScreen(point));
        }

        private void TrialDragLeave(object sender, DragEventArgs e)
        {
            trialDropData = null;
            trialDropSource = null;
            page.FileDataGrid_DragLeave(sender, e);
        }

        private async void TrialDrop(object sender, DragEventArgs e)
        {
            trialDropData = null;
            trialDropSource = null;
            page.ClearDataGridDragFeedback();
            e.Handled = true;
            e.Effects = DragDropEffects.None;
            if (!FileDropInput.HasFiles(e.Data) || sender is not TrialGrid trial || rows is not { } source ||
                tab?.ViewModel is not { } model ||
                GetTrialDropDestination(trial, source, model, e.GetPosition(trial)) is not { Length: > 0 } destination)
                return;

            var operation = page.DropFileItemsAsync(e.Data, destination, e.KeyStates, e.AllowedEffects, out var reportedEffect);
            e.Effects = reportedEffect;
            await operation;
        }
    }
}
#endif
