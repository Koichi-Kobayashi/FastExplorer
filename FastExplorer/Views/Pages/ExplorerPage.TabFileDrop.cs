using System.Collections.ObjectModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Controls;
using System.Windows.Threading;
using Chappy.Wpf.Controls.Util;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    public static readonly DependencyProperty IsTabFileDropTargetProperty = DependencyProperty.RegisterAttached(
        "IsTabFileDropTarget", typeof(bool), typeof(ExplorerPage), new PropertyMetadata(false));

    public static bool GetIsTabFileDropTarget(DependencyObject target) => (bool)target.GetValue(IsTabFileDropTargetProperty);
    public static void SetIsTabFileDropTarget(DependencyObject target, bool value) => target.SetValue(IsTabFileDropTargetProperty, value);

    private sealed record TabFileHover(TabControl Owner, FrameworkElement Header, ExplorerTab Tab, string? Path);

    private DispatcherTimer? _tabFileHoverTimer;
    private DispatcherOperation? _tabFileLeave;
    private TabFileHover? _tabFileHover;
    private IDataObject? _tabFileData;
    private List<string> _tabFilePaths = [];
    private Task<FileLocation?>? _tabFileValidation;
    private CancellationTokenSource? _tabFileValidationCancellation;
    private (DragDropKeyStates Keys, DragDropEffects Allowed, DragDropEffects Effect)? _tabFileEffect;
    private DragDropKeyStates _tabFilePreference;
    private bool _tabFileInternal;

    private bool HandleTabFileDrag(TabControl owner, DragEventArgs e, bool drop)
    {
        try
        {
            if (!ReferenceEquals(_tabFileData, e.Data) && !FileDropInput.HasFiles(e.Data)) return false;

            var hit = owner.InputHitTest(e.GetPosition(owner)) as DependencyObject;
            var side = VirtualTreeUtil.FindAncestor<SideTabStrip>(hit);
            FrameworkElement? header = side != null ? side.GetFileDropHeader(hit)
                : VirtualTreeUtil.FindAncestor<Wpf.Ui.Controls.TabViewItem>(hit);
            if (side == null && header == null &&
                owner.Template?.FindName("PART_SelectedContentHost", owner) is FrameworkElement content &&
                new Rect(content.RenderSize).Contains(e.GetPosition(content)))
            {
                ClearTabFileHover();
                return true; // Leave the routed event available to the file list.
            }

            e.Handled = true;
            e.Effects = DragDropEffects.None;
            if (header?.DataContext is not ExplorerTab tab || GetFileDropTabs(owner)?.Contains(tab) != true)
            {
                ClearTabFileHover();
                return true;
            }

            _tabFileLeave?.Abort();
            _tabFileLeave = null;
            if (!ReferenceEquals(_tabFileData, e.Data))
            {
                ClearTabFileHover();
                _tabFilePaths = FileDropInput.GetPaths(e.Data);
                _tabFileInternal = FileDropInput.HasInternalItems(e.Data);
                _tabFilePreference = FileDropInput.WithShellPreference(e.Data, DragDropKeyStates.None);
                _tabFileData = e.Data;
            }

            var path = GetTabFileDropPath(tab);
            var target = new TabFileHover(owner, header, tab, path);
            if (_tabFileHover != target)
            {
                bool sameHeader = _tabFileHover?.Header == header && _tabFileHover.Tab == tab;
                bool continueHover = sameHeader && _tabFileHoverTimer?.IsEnabled == true;
                ClearTabFileTarget();
                _tabFileHover = target;
                header.Unloaded += TabFileHeaderUnloaded;
                header.IsVisibleChanged += TabFileHeaderVisibilityChanged;
                if (!drop && (!sameHeader || continueHover) && _tabFilePaths.Count > 0 &&
                    (e.KeyStates & DragDropKeyStates.RightMouseButton) == 0 && !IsTabFileHoverActive(target))
                    StartTabFileHoverTimer();

                if (path != null && _tabFilePaths.Count > 0 && !drop)
                {
                    var paths = _tabFilePaths;
                    _tabFileValidationCancellation = new();
                    var cancellation = _tabFileValidationCancellation.Token;
                    _tabFileValidation = Task.Run(() => TabFileDrop.Validate(paths, path, cancellation), cancellation);
                }
            }

            var keys = e.KeyStates;
            if ((keys & (DragDropKeyStates.ControlKey | DragDropKeyStates.ShiftKey | DragDropKeyStates.AltKey)) == 0)
                keys |= _tabFilePreference;
            var allowed = e.AllowedEffects;
            if (_tabFileEffect is not { } cached || cached.Keys != keys || cached.Allowed != allowed)
                _tabFileEffect = (keys, allowed, path == null ? DragDropEffects.None : TabFileDrop.GetEffect(_tabFilePaths, path, keys, allowed));
            var effect = _tabFileEffect.Value.Effect;
            var location = _tabFileValidation is { IsCompletedSuccessfully: true } validation ? validation.Result : null;
            bool rejected = _tabFileValidation?.IsCompleted == true && location == null;
            if (drop)
            {
                var paths = _tabFilePaths;
                // An external source must never interpret a pending move as permission to delete.
                if (_tabFileInternal && location != null) e.Effects = effect;
                ClearTabFileHover();
                if (!rejected && effect != DragDropEffects.None && path != null)
                    _ = TransferFromTabDropAsync(paths, path, keys, allowed, location);
            }
            else
            {
                e.Effects = rejected ? DragDropEffects.None : effect;
                SetIsTabFileDropTarget(header, location != null && e.Effects != DragDropEffects.None);
            }
            return true;
        }
        catch (Exception error) when (error is ExternalException or IOException or InvalidOperationException or ArgumentException or NotSupportedException)
        {
            ClearTabFileHover();
            e.Handled = true;
            e.Effects = DragDropEffects.None;
            return true;
        }
    }

    private static string? GetTabFileDropPath(ExplorerTab tab)
    {
        var model = tab.ViewModel;
        if (model == null || model.IsHomePage || model.IsNetworkContainer || model.IsRecycleBinView || model.IsTagView ||
            string.IsNullOrWhiteSpace(model.CurrentPath) || !Path.IsPathFullyQualified(model.CurrentPath))
            return null;
        return Path.TrimEndingDirectorySeparator(Path.GetFullPath(model.CurrentPath));
    }

    private ObservableCollection<ExplorerTab>? GetFileDropTabs(TabControl owner)
    {
        var tabs = !ViewModel.IsSplitPaneEnabled && owner == SinglePaneTabControl ? ViewModel.Tabs
            : ViewModel.IsSplitPaneEnabled && owner == LeftPaneTabControl ? ViewModel.LeftPaneTabs
            : ViewModel.IsSplitPaneEnabled && owner == RightPaneTabControl ? ViewModel.RightPaneTabs
            : null;
        return ReferenceEquals(owner.ItemsSource, tabs) ? tabs : null;
    }

    private bool IsTabFileHoverActive(TabFileHover target) =>
        target.Owner.SelectedItem == target.Tab && (!ViewModel.IsSplitPaneEnabled ||
            ViewModel.ActivePane == (target.Owner == RightPaneTabControl ? 2 : 0));

    private void StartTabFileHoverTimer()
    {
        _tabFileHoverTimer ??= new DispatcherTimer(TimeSpan.FromMilliseconds(700), DispatcherPriority.Input, ActivateHoveredFileTab, Dispatcher);
        _tabFileHoverTimer.Start();
    }

    private void ActivateHoveredFileTab(object? sender, EventArgs e)
    {
        _tabFileHoverTimer!.Stop();
        if (_tabFileHover is { Header.IsVisible: true } target && target.Header.DataContext == target.Tab &&
            GetFileDropTabs(target.Owner) is { } tabs && tabs.Contains(target.Tab))
            ViewModel.SelectTabInCollection(tabs, target.Tab);
    }

    private void DeferTabFileDragLeave(TabControl owner)
    {
        if (_tabFileHover?.Owner != owner || _tabFileLeave != null) return;
        // WPF sends Leave and Enter when moving between descendants of the same header.
        _tabFileLeave = Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(ClearTabFileHover));
    }

    private void TabFileHeaderUnloaded(object sender, RoutedEventArgs e) => ClearTabFileHover();
    private void TabFileHeaderVisibilityChanged(object sender, DependencyPropertyChangedEventArgs e)
    {
        if (e.NewValue is false) ClearTabFileHover();
    }

    private void ClearTabFileTarget()
    {
        _tabFileHoverTimer?.Stop();
        _tabFileValidationCancellation?.Cancel();
        _tabFileValidationCancellation?.Dispose();
        _tabFileValidationCancellation = null;
        _tabFileValidation = null;
        _tabFileEffect = null;
        if (_tabFileHover is { Header: var header })
        {
            header.Unloaded -= TabFileHeaderUnloaded;
            header.IsVisibleChanged -= TabFileHeaderVisibilityChanged;
            header.ClearValue(IsTabFileDropTargetProperty);
        }
        _tabFileHover = null;
    }

    private void ClearTabFileHover()
    {
        _tabFileLeave?.Abort();
        _tabFileLeave = null;
        ClearTabFileTarget();
        _tabFileData = null;
        _tabFilePaths = [];
    }

    private async Task TransferFromTabDropAsync(List<string> paths, string destination, DragDropKeyStates keys,
        DragDropEffects allowed, FileLocation? hoveredLocation)
    {
        var location = await BackgroundFileWork.Run(() =>
        {
            if (hoveredLocation is { IsCurrent: false }) return null;
            return TabFileDrop.Validate(paths, destination, CancellationToken.None);
        });
        if (location == null) return;
        await ViewModel.DropItemsAsync(paths, destination, FileDropInput.ForceCopy(keys, allowed),
            FileDropInput.ForceMove(keys), location);
    }
}
