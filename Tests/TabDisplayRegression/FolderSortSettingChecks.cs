using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Xml.Linq;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastExplorer.Views.Pages.SettingsPage;

internal static partial class Program
{
    private static void CheckFolderSortSetting(string root, WindowSettingsService service)
    {
        foreach (bool split in new[] { false,true })
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side }) {
            service.SetFolderSortMode(FolderSortMode.AlwaysFoldersFirst);
            var owner = new ExplorerPageViewModel(new FileSystemService((_,_)=>{}), windowSettingsService:service) { TabDisplayMode = placement };
            var first = Tab("folder-order",service); owner.Tabs.Add(first); owner.SelectedTab = first;
            if (split) owner.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] {owner.SelectedLeftPaneTab!,owner.SelectedRightPaneTab!} : [first];
            foreach(var tab in tabs) {
                var model = tab.ViewModel; model.IsHomePage = false; model.ViewMode = ViewMode.Details; model.Items.Clear();
                foreach(bool directory in new[] {false,true}) foreach(int n in new[] {10,2,1}) model.Items.Add(new FileSystemItem {
                    Name = (directory ? "folder" : "file") + n, FullPath = $@"Z:\absent\{directory}-{n}", IsDirectory = directory,
                    Size = n, LastModified = new DateTime(2026,1,n) });
                model.SortByColumn("Name"); Await(model.PendingSort); model.SortByColumn("Descending"); Await(model.PendingSort);
            }
            if (split) { tabs[1].ViewModel.SortByColumn("LastModified"); Await(tabs[1].ViewModel.PendingSort); tabs[1].ViewModel.SortByColumn("Descending"); Await(tabs[1].ViewModel.PendingSort); }
            var page = new ExplorerPage(owner); SetField(page,"_cachedWindowSettingsService",service);
            var window = new Window { Content = page, Width = 1300, Height = 700, ShowInTaskbar=false };
            try {
                window.Show(); Pump();
                var grids = Descendants<DataGrid>(page).Where(g=>g.IsVisible && tabs.Contains(g.DataContext as ExplorerTab)).ToArray();
                Assert(grids.Length == tabs.Length,"All grids attached");
                var saved = grids.ToDictionary(g=>g,g=> {
                    var model = ((ExplorerTab)g.DataContext).ViewModel;
                    var chosen = model.Items.Where(i=>!i.IsDirectory).Take(2).ToArray();
                    g.SelectedItems.Clear(); foreach(var item in chosen) g.SelectedItems.Add(item);
                    g.CurrentCell = new DataGridCellInfo(chosen[0],g.Columns.First(c=>c.SortMemberPath=="Name"));
                    return (Selected:chosen, Cell:g.CurrentCell, Column:model.SortColumn, Ascending:model.SortAscending);
                });
                FileListDirectionalNavigation.FocusItem(grids[0],saved[grids[0]].Cell.Item); Pump();
                foreach(var grid in grids) { grid.SelectedItems.Clear(); foreach(var selected in saved[grid].Selected) grid.SelectedItems.Add(selected); }
                Assert(grids.All(g=>g.SelectedItems.Count==2),"Fixture starts with multiple selection");
                foreach(var mode in new[] {FolderSortMode.Explorer,FolderSortMode.AlwaysFoldersFirst}) {
                    var settings = new SettingsViewModel(service) {FolderSortMode=mode};
                    foreach(var tab in tabs) Await(tab.ViewModel.PendingSort); Pump();
                    foreach(var grid in grids) {
                        var model = ((ExplorerTab)grid.DataContext).ViewModel; var prior = saved[grid];
                        string[] expected = mode == FolderSortMode.Explorer ? ["file10","file2","file1","folder10","folder2","folder1"] : ["folder10","folder2","folder1","file10","file2","file1"];
                        Assert(model.Items.Select(i=>i.Name).SequenceEqual(expected),"Actual mode order");
                        Assert(model.SortColumn==prior.Column && model.SortAscending==prior.Ascending,"Column/direction retained");
                        Assert(prior.Selected.All(i=>grid.SelectedItems.Contains(i)) && grid.SelectedItems.Count==2,"Multiple selection retained");
                        Assert(grid.CurrentCell.Item==prior.Cell.Item && grid.CurrentCell.Column==prior.Cell.Column,"CurrentCell retained");
                        Assert(grid.Columns.Single(c=>c.SortMemberPath==model.SortColumn).SortDirection==ListSortDirection.Descending,"Arrow retained");
                    }
                    Assert(grids[0].IsKeyboardFocusWithin,"Focused list retained");
                }
                Assert(owner.TabDisplayMode==placement && owner.IsSplitPaneEnabled==split,"Layout unchanged");
                foreach(var viewMode in Enum.GetValues<ViewMode>().Where(mode=>mode!=ViewMode.Details))
                {
                    foreach(var tab in tabs) tab.ViewModel.ViewMode=viewMode;
                    Pump();
                    var lists=Descendants<ListView>(page).Where(list=>list.IsVisible && tabs.Contains(list.DataContext as ExplorerTab)).ToArray();
                    Assert(lists.Length==tabs.Length,"All non-details lists attached");
                    var chosen=lists.ToDictionary(list=>list,list=>((ExplorerTab)list.DataContext).ViewModel.Items.Where(i=>!i.IsDirectory).Take(2).ToArray());
                    FileListDirectionalNavigation.FocusItem(lists[0],chosen[lists[0]][0]); Pump();
                    foreach(var list in lists) {list.SelectedItems.Clear(); foreach(var item in chosen[list]) list.SelectedItems.Add(item);}
                    service.SetFolderSortMode(FolderSortMode.Explorer);
                    foreach(var tab in tabs) Await(tab.ViewModel.PendingSort); Pump();
                    foreach(var list in lists)
                    {
                        Assert(list.Items.Cast<FileSystemItem>().Select(i=>i.Name).SequenceEqual(new[] {"file10","file2","file1","folder10","folder2","folder1"}),"Non-details mode order " + viewMode);
                        Assert(list.SelectedItems.Count==2 && chosen[list].All(i=>list.SelectedItems.Contains(i)),"Non-details multiple selection " + viewMode);
                    }
                    Assert(lists[0].IsKeyboardFocusWithin,"Non-details focus " + viewMode);
                    service.SetFolderSortMode(FolderSortMode.AlwaysFoldersFirst);
                    foreach(var tab in tabs) Await(tab.ViewModel.PendingSort); Pump();
                }
                Console.WriteLine($"PASS folder setting live UI {split}/{placement}");
            } finally { window.Close(); Pump(); foreach(var tab in tabs) tab.ViewModel.CleanupTabResources(); }
        }
        foreach(var language in new[] {"ja-JP","en-US"}) {
            LocalizationHelper.CurrentLanguageCode=language;
            var settings = new SettingsViewModel(service);
            var page = new FileListSettingsPage(settings);
            var window = new Window { Content=page,Width=900,Height=800,ShowInTaskbar=false };
            try {
                window.Show(); Pump();
                var combo=(ComboBox)page.FindName("FolderSortModeComboBox");
                Assert(combo.SelectedValue is FolderSortMode.AlwaysFoldersFirst,"UI default A");
                foreach(var mode in new[] {FolderSortMode.Explorer,FolderSortMode.AlwaysFoldersFirst}) {
                    combo.SelectedValue=mode; Pump();
                    Assert(service.GetSettings().FolderSortMode==mode,"UI binding writes global setting");
                    Assert(Descendants<TextBlock>(page).Any(t=>t.Text==LocalizationHelper.GetString(mode==FolderSortMode.Explorer?"FolderSortExplorerDescription":"FolderSortAlwaysFirstDescription")),"Localized description");
                }
                Console.WriteLine("PASS settings UI " + language);
            } finally {window.Close(); Pump();}
        }
        string strings=Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,"../../../../../FastExplorer/Strings"));
        foreach(var file in Directory.GetFiles(strings,"Resources.resw",SearchOption.AllDirectories)) {
            var doc=XDocument.Load(file);
            foreach(var key in new[] {"FolderSortOrder","FolderSortAlwaysFirst","FolderSortExplorer","FolderSortAlwaysFirstDescription","FolderSortExplorerDescription"})
                Assert(doc.Root!.Elements("data").Count(e=>(string?)e.Attribute("name")==key && !string.IsNullOrWhiteSpace(e.Element("value")?.Value))==1,"All languages have one nonempty key " + key);
        }
    }
}
