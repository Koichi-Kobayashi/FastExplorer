using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using Chappy.Wpf.Controls.Util;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private bool HandleWindowTabDrop(object sender, DragEventArgs e, bool apply)
    {
        var transfer = TabDragData.ReadTransfer(e.Data);
        if (transfer == null || transfer.ProcessId == Environment.ProcessId) return false;
        e.Handled = true;
        e.Effects = DragDropEffects.None;
        if (!transfer.CanMove || (e.AllowedEffects & DragDropEffects.Move) == 0 ||
            sender is not TabControl owner || owner.ItemsSource is not ObservableCollection<ExplorerTab> tabs) return true;

        var side = VirtualTreeUtil.FindAncestor<SideTabStrip>(e.OriginalSource as DependencyObject);
        FrameworkElement surface = side?.FindName("TabList") as FrameworkElement ?? owner;
        bool vertical = side != null;
        var point = e.GetPosition(surface);
        var entries = PaneTabDrop.Entries(surface, vertical).ToArray();
        double headerEnd = vertical ? surface.ActualHeight : entries.Length == 0 ? 40 :
            entries.Max(item => item.TranslatePoint(new Point(0, item.ActualHeight), surface).Y);
        if (point.X < 0 || point.X > surface.ActualWidth || point.Y < 0 || point.Y > headerEnd) return true;

        var target = entries.Where(item => item.DataContext is ExplorerTab)
            .OrderBy(item =>
            {
                var start = item.TranslatePoint(new Point(), surface);
                return Math.Abs((vertical ? start.Y + item.ActualHeight / 2 : start.X + item.ActualWidth / 2) - (vertical ? point.Y : point.X));
            }).FirstOrDefault();
        var anchor = target?.DataContext as ExplorerTab;
        bool after = target == null || (vertical ? e.GetPosition(target).Y > target.ActualHeight / 2 : e.GetPosition(target).X > target.ActualWidth / 2);
        if (!apply) { e.Effects = DragDropEffects.Move; return true; }

        ExplorerTab? imported = null;
        try
        {
            imported = ViewModel.ImportTransferredTab(transfer, tabs, anchor, after);
            RefreshAfterPaneTabMove();
            if (!TabDragData.Acknowledge(transfer))
            {
                ViewModel.RemoveTransferredTab(imported);
                return true;
            }
            e.Effects = DragDropEffects.Move;
        }
        catch
        {
            if (imported != null && tabs.Contains(imported)) ViewModel.RemoveTransferredTab(imported);
            // 受領通知を出さなければ、送り元は元のタブを保持する。
        }
        return true;
    }
}
