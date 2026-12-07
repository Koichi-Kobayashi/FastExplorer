using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Windows;
using Wpf.Ui.Controls;
using MenuItem = Wpf.Ui.Controls.MenuItem;

namespace FastExplorer.ShellContextMenu;

public partial class FilesContextMenuWrapper
{
    private static MenuItem CreateCompressionMenu(string[] paths, Window owner, ExplorerViewModel? model,
        Brush background, Brush border, Brush foreground, Action? clicked, ContextMenu menu)
    {
        var name = ArchiveCreation.DefaultName(paths);
        var parent = ActionItem(LocalizationHelper.GetString("Compress", "圧縮"), SymbolRegular.Document24,
            background, foreground, () => { });
        parent.Command = null;
        RegisterBuiltIn(parent, "BuiltIn.Compress");
        ConfigureArchiveSubmenu(parent, background, border, foreground);

        void Add(string label, ArchiveCreation.Options? options)
        {
            parent.Items.Add(ActionItem(label, SymbolRegular.Document24, background, foreground, () =>
            {
                clicked?.Invoke();
                menu.IsOpen = false;
                _ = RunCompressionAsync(paths, name, options, owner, model);
            }));
        }

        Add(LocalizationHelper.GetString("CreateArchive", "アーカイブを作成"), null);
        foreach (var format in Enum.GetValues<ArchiveCreation.Format>())
            Add(LocalizationHelper.GetString("CreateNamedArchive", "{0} を作成", name + ArchiveCreation.Extension(format)),
                new ArchiveCreation.Options(name, format));
        return parent;
    }

    private static void ConfigureArchiveSubmenu(MenuItem parent, Brush background, Brush border, Brush foreground)
    {
        parent.Loaded += (_, _) =>
        {
            parent.ApplyTemplate();
            if (parent.Template?.FindName("Popup", parent) is System.Windows.Controls.Primitives.Popup
                { Child: FrameworkElement popupRoot }) Grid.SetIsSharedSizeScope(popupRoot, true);
        };
        parent.SubmenuOpened += (_, _) => ApplySubmenuStyle(parent, background, border, foreground);
    }

    private static async Task RunCompressionAsync(string[] paths, string name, ArchiveCreation.Options? options,
        Window owner, ExplorerViewModel? model)
    {
        int revision = model?.FolderPathRevision ?? 0;
        try
        {
            string? native = null;
            if (options == null)
            {
                var availability = await Task.Run(() => (Zip: SevenZipWriterNative.IsAvailable(),
                    Legacy: ArchiveCreation.FindNativeCompressor(paths)));
                native = availability.Legacy;
                options = await CreateArchiveDialog.ShowAsync(owner, name, availability.Zip, native != null);
                if (options == null) return;
            }
            var published = options.Format == ArchiveCreation.Format.Zip
                ? await new ArchiveProgressDialog(owner, options).RunAsync(paths, options)
                : await Task.Run(() => ArchiveCreation.CreateAsync(paths, options, native));
            FileOperationChanges.Notify(published);
            if (model == null || revision != model.FolderPathRevision ||
                !string.Equals(Path.GetDirectoryName(published[0]), Path.TrimEndingDirectorySeparator(model.CurrentPath),
                    StringComparison.OrdinalIgnoreCase)) return;

            model.AfterPasteRowsPublished([published[0]], () => owner.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, () =>
            {
                if (revision == model.FolderPathRevision)
                    FileListDialogFocus.RevealItems(owner, model, [published[0]], focus: options.Format != ArchiveCreation.Format.Zip);
            }));
        }
        catch (OperationCanceledException) { }
        catch (Exception error)
        {
            var message = new Wpf.Ui.Controls.MessageBox
            {
                Owner = owner,
                Title = LocalizationHelper.GetString("Error", "エラー"),
                Content = LocalizationHelper.GetString("CompressionError", "圧縮中にエラーが発生しました。\n{0}", error.Message),
                CloseButtonText = "OK"
            };
            await message.ShowCenteredAsync();
        }
    }
}
