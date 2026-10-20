using System.ComponentModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using TabView = Wpf.Ui.Controls.TabView;
using TabViewItem = Wpf.Ui.Controls.TabViewItem;
using TabGroup = Wpf.Ui.Controls.TabGroup;

internal static partial class Program
{
    private static void CheckGroupedTagVisibility(ExplorerPageViewModel vm, ExplorerPage page, Window window,
        TabView owner, ExplorerTab member, ExplorerTab ungrouped, TabGroup group, string theme)
    {
        var originalLabel = member.FolderTagLabel;
        var originalToolTip = member.TagToolTip;
        var originalSelection = vm.SelectedTab;
        void Check(ExplorerTab tab, string operation)
        {
            Pump(); window.UpdateLayout();
            FrameworkElement row = vm.TabDisplayMode == TabDisplayMode.Top
                ? Descendants<TabViewItem>(page).Single(item => item.IsVisible && ReferenceEquals(item.DataContext, tab))
                : Descendants<ListBoxItem>(page).Single(item => item.IsVisible && ReferenceEquals(item.DataContext, tab));
            var label = Descendants<TextBlock>(row).Single(block =>
                System.Windows.Data.BindingOperations.GetBinding(block, TextBlock.TextProperty)?.Path.Path == nameof(ExplorerTab.FolderTagLabel));
            Assert(label.Text == tab.FolderTagLabel && label.IsVisible && label.ActualWidth > 0,
                theme + " " + vm.TabDisplayMode + ": " + operation + " shows tag on the actual tab model");
            Assert(ReferenceEquals(label.DataContext, tab), theme + ": tag DataContext remains ExplorerTab");
        }

        foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
            if (mode == TabDisplayMode.Side)
            {
                var strip = Descendants<SideTabStrip>(page).Single(item => item.IsVisible);
                strip.Width = 180; Pump();
                var list = (ListBox)strip.FindName("TabList");
                var row = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(member);
                Console.WriteLine($"{theme}: default Side width={strip.ActualWidth}, list={list.ActualWidth}, grouped row={row.ActualWidth}, label={member.FolderTagLabel}");
            }
            Check(member, "group member at default width");
            Check(ungrouped, "ungrouped tab at default width");
            if (mode == TabDisplayMode.Side)
            {
                var strip = Descendants<SideTabStrip>(page).Single(item => item.IsVisible);
                foreach (double width in new[] { 160d, 140d, 96d, 180d })
                {
                    strip.Width = width;
                    Check(member, "group member at strip width " + width);
                    Check(ungrouped, "ungrouped tab at strip width " + width);
                }
            }
            owner.TrySetGroupExpanded(group, false); Pump();
            Assert(member.FolderTagLabel == originalLabel && member.TagToolTip == originalToolTip,
                theme + ": collapse preserves tag data");
            owner.TrySetGroupExpanded(group, true);
            Check(member, "expanded group");
            Assert(owner.TryAssignTabToGroup(member, null), theme + ": remove tagged member from group");
            Check(member, "removed group member");
            Assert(owner.TryAssignTabToGroup(member, group.Id), theme + ": return tagged member to group");
            Check(member, "returned group member");
            vm.SelectedTab = member; Pump(); vm.SelectedTab = ungrouped;
            Check(member, "tab selection round trip");

            // Exercise the same model notification path used by the database refresh.
            var notifications = new HashSet<string?>();
            PropertyChangedEventHandler handler = (_, e) => notifications.Add(e.PropertyName);
            member.PropertyChanged += handler;
            try
            {
                var setTags = typeof(ExplorerTab).GetMethod("SetFolderTags", BindingFlags.Instance | BindingFlags.NonPublic)!;
                setTags.Invoke(member, [new[] { "変更" }]);
                Check(member, "renamed tag");
                Assert(notifications.Contains(nameof(ExplorerTab.FolderTagLabel)) && notifications.Contains(nameof(ExplorerTab.TagToolTip)),
                    theme + ": tag text and tooltip notify changes");
                setTags.Invoke(member, [Array.Empty<string>()]); Pump(); window.UpdateLayout();
                Assert(!Descendants<TextBlock>(page).Any(block => ReferenceEquals(block.DataContext, member)
                    && System.Windows.Data.BindingOperations.GetBinding(block, TextBlock.TextProperty)?.Path.Path == nameof(ExplorerTab.FolderTagLabel)
                    && block.IsVisible), theme + ": deleted tags hide the label");
                setTags.Invoke(member, [new[] { "個人開発", "重要", "作業中" }]);
                Check(member, "restored tags");
            }
            finally { member.PropertyChanged -= handler; }
        }
        Assert(member.FolderTagLabel == originalLabel && member.TagToolTip == originalToolTip,
            theme + ": display and membership operations retain original tag data");
        vm.SelectedTab = originalSelection;
    }
}
