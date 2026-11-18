using System.Windows;
using System.Windows.Input;
using FastExplorer.ShellContextMenu;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private bool TryExtractShortcut(Key key, ModifierKeys modifiers)
    {
        if (!FilesContextMenuWrapper.TryGetExtractionMode(key, modifiers, out var mode) ||
            _isRenaming || IsTextInput(Keyboard.FocusedElement as DependencyObject) ||
            SelectedNavigationTab is not { } tab || Window.GetWindow(this) is not { } owner) return false;
        var model = tab.ViewModel;
        var paths = model.SelectedItems.Count > 0 ? model.SelectedItems.Select(item => item.FullPath).ToArray() :
            model.SelectedItem is { } selected ? [selected.FullPath] : Array.Empty<string>();
        if ((mode == FilesContextMenuWrapper.ExtractionMode.ChooseDestination && paths.Length != 1) ||
            !FilesContextMenuWrapper.CanExtractArchives(paths)) return false;
        _ = FilesContextMenuWrapper.RunExtractionAsync(paths, mode, owner, model);
        return true;
    }
}
