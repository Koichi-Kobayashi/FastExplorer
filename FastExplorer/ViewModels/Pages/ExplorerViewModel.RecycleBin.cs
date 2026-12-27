using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.Helpers;
using System.Windows;
using Wpf.Ui.Controls;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    internal Func<string, Task<bool>>? ConfirmRecycleBinDeletionOverride { get; set; }

    internal Task DeleteRecycleBinItemsAsync(IReadOnlyList<FileSystemItem> items)
        => DeleteRecycleBinSelectionAsync(items, shiftDelete: false);

    private Task DeleteRecycleBinSelectionAsync(IReadOnlyList<FileSystemItem> items, bool shiftDelete)
    {
        if (items.Count == 0) return Task.CompletedTask;
        var service = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
        var message = items.Count == 1
            ? LocalizationHelper.GetString("PermanentDeleteConfirmMessage", new object[] { items[0].Name })
            : LocalizationHelper.GetString("PermanentDeleteConfirmMessageMultiple", new object[] { items.Count });
        return service == null ? Task.CompletedTask :
            ProcessRecycleBinItemsAsync(items, this,
                (path, date) => service.DeleteFromRecycleBinAsync(path, date, showConfirmation: false),
                beforeOperation: () => ConfirmRecycleBinDeletionAsync(message, shiftDelete ? DeleteTarget.Snapshot(items) : null));
    }

    private async Task<bool> ConfirmRecycleBinDeletionAsync(string message, DeleteTarget.Selection[]? selection)
    {
        if (ConfirmRecycleBinDeletionOverride is { } confirm) return await confirm(message);
        var dispatcher = Application.Current?.Dispatcher;
        if (dispatcher == null) return false;
        var result = await dispatcher.InvokeAsync(async () =>
        {
            var owner = Application.Current?.MainWindow;
            owner?.Activate();
            var dialog = selection != null ? new PermanentDeleteConfirmation(selection) : new Wpf.Ui.Controls.MessageBox
            {
                Title = LocalizationHelper.GetString("DeleteConfirmTitle"),
                Content = message,
                PrimaryButtonText = LocalizationHelper.GetString("PermanentDelete"),
                CloseButtonText = LocalizationHelper.GetString("Cancel"),
                DefaultFocusedButton = Wpf.Ui.Controls.MessageBoxButton.Close,
                Owner = owner
            };
            dialog.Owner = owner;
            return await dialog.ShowCenteredAsync();
        });
        return await result == Wpf.Ui.Controls.MessageBoxResult.Primary;
    }

    internal static async Task ProcessRecycleBinItemsAsync(IReadOnlyList<FileSystemItem> items,
        ExplorerViewModel viewModel, Func<string, DateTime?, Task<bool>> operation,
        Func<string, Task>? afterSuccess = null, Func<Task<bool>>? beforeOperation = null)
    {
        // 一覧の再読み込みで項目が変わっても、削除先と削除世代を変更しない。
        var targets = items.Where(item => item != null).Select(item => (
            Item: item, FullPath: item.FullPath, OriginalPath: item.OriginalPath, DeletedDate: item.DeletedDate,
            Path: string.IsNullOrWhiteSpace(item.FullPath) ? item.OriginalPath : item.FullPath)).ToArray();
        // 確認中に選択・パス・削除日時が変わっても、確認前に固定した対象だけを操作する。
        if (beforeOperation != null && !await beforeOperation()) return;
        foreach (var target in targets)
        {
            var item = target.Item;
            var originalPath = target.Path;
            if (string.IsNullOrWhiteSpace(originalPath))
                continue;

            var deletedAt = target.DeletedDate == DateTime.MinValue ? (DateTime?)null : target.DeletedDate;
            if (!await operation(originalPath, deletedAt))
                continue;

            // 復元後の移動が失敗しても、元の場所への復元は完了している。
            // 同じ表示オブジェクトが別の項目・世代になっていたら、一覧から取り除かない。
            if (item.FullPath == target.FullPath && item.OriginalPath == target.OriginalPath && item.DeletedDate == target.DeletedDate)
                viewModel.RemoveItemsFromView(new[] { item });
            if (afterSuccess != null)
                await afterSuccess(originalPath);
        }
    }

}
