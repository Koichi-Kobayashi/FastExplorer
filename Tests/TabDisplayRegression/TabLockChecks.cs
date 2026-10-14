using System.Collections.ObjectModel;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckTabLocks(string root)
    {
        foreach (var pane in new[] { "Single", "Left", "Right" })
        {
            var service = FakeService(Path.Combine(root, "locks-" + pane + ".json"));
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service)
                { IsSplitPaneEnabled = pane != "Single" };
            var tabs = pane == "Single" ? vm.Tabs : pane == "Left" ? vm.LeftPaneTabs : vm.RightPaneTabs;
            var values = "ABCDE".Select(c => Tab(c.ToString(), service)).ToArray();
            foreach (var tab in values)
            {
                var path = Path.Combine(root, pane + "-" + tab.Title); Directory.CreateDirectory(path);
                tab.CurrentPath = path; tab.ViewModel.CurrentPath = path;
                tabs.Add(tab);
                Assert(!tab.IsLocked && tab.CanClose, pane + ": new tab is unlocked");
            }
            var a=values[0]; var b=values[1]; var c=values[2]; var d=values[3]; var e=values[4];
            void Select(ExplorerTab tab)
            {
                if (pane == "Single") vm.SelectedTab = tab;
                else if (pane == "Left") { vm.SelectedLeftPaneTab = tab; vm.ActivePane = 0; }
                else { vm.SelectedRightPaneTab = tab; vm.ActivePane = 2; }
            }
            ExplorerTab? Selected() => pane == "Single" ? vm.SelectedTab : pane == "Left" ? vm.SelectedLeftPaneTab : vm.SelectedRightPaneTab;
            Select(c);
            vm.LockTabCommand.Execute(b); vm.LockTabCommand.Execute(d);
            Assert(tabs.SequenceEqual(new[] { b,d,a,c,e }) && Selected() == c, pane + ": locking moves tabs to priority prefix without changing selection");
            vm.CloseTabCommand.Execute(b);
            Assert(tabs.Contains(b) && !b.CanClose, pane + ": individual close protects locked tabs");
            Select(b); vm.CloseSelectedTabCommand.Execute(null);
            Assert(tabs.Contains(b), pane + ": shortcut command protects locked selection");
            vm.MoveTabToNewWindowCommand.Execute(b);
            Assert(tabs.Contains(b), pane + ": moving to another window cannot bypass locked close protection");
            vm.UnlockTabCommand.Execute(b);
            Assert(tabs.SequenceEqual(new[] { d,b,a,c,e }) && b.CanClose && Selected() == b, pane + ": unlocking moves to start of normal group");
            vm.LockTabCommand.Execute(b); vm.ReorderTab(b,d,tabs); vm.ReorderTab(e,a,tabs);
            Assert(tabs.SequenceEqual(new[] { b,d,e,a,c }), pane + ": both groups can reorder internally");
            var before = tabs.ToArray();
            vm.ReorderTab(b,e,tabs); vm.ReorderTab(e,b,tabs);
            Assert(tabs.SequenceEqual(before), pane + ": shared reorder rejects both directions across lock boundary");
            Assert(!TabOrderRules.CanInsert(tabs,b,tabs.Count) && !TabOrderRules.CanInsert(tabs,e,0), pane + ": insertion cannot cross groups");
            Select(c);
            foreach (var mode in new[] { TabDisplayMode.Side, TabDisplayMode.Top, TabDisplayMode.Side })
            {
                vm.ChangeTabDisplayModeCommand.Execute(mode);
                Assert(tabs.SequenceEqual(before) && b.IsLocked && d.IsLocked && Selected() == c, pane + ": display switch preserves lock state and order");
            }
            var settings = service.GetSettings();
            settings.IsSplitPaneEnabled = vm.IsSplitPaneEnabled;
            vm.SaveTabSession(settings); service.SaveSettings(settings);
            var decoded = JsonSerializer.Deserialize<WindowSettings>(File.ReadAllText((string)GetField(service,"_settingsFilePath")!),
                new JsonSerializerOptions { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
            var reloadedService = FakeService(Path.Combine(root,"reloaded-"+pane+".json"));
            SetField(reloadedService,"_settings",decoded);
            var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: reloadedService)
                { IsSplitPaneEnabled = vm.IsSplitPaneEnabled };
            Invoke(restored,"RestoreTabs"); Pump();
            var restoredTabs = pane == "Single" ? restored.Tabs : pane == "Left" ? restored.LeftPaneTabs : restored.RightPaneTabs;
            Assert(restoredTabs.Select(t=>t.CurrentPath).SequenceEqual(before.Select(t=>t.CurrentPath)), pane + ": restart restores group order");
            Assert(restoredTabs.Select(t=>t.IsLocked).SequenceEqual(before.Select(t=>t.IsLocked)), pane + ": restart restores per-tab locks");
            var restoredSelected = pane == "Single" ? restored.SelectedTab : pane == "Left" ? restored.SelectedLeftPaneTab : restored.SelectedRightPaneTab;
            Assert(restoredSelected?.CurrentPath == c.CurrentPath, pane + ": restart restores selected tab");
            Models.AddRange(restored.Tabs.Concat(restored.LeftPaneTabs).Concat(restored.RightPaneTabs).Select(t=>t.ViewModel));
            vm.CloseOtherTabsCommand.Execute(c);
            Assert(tabs.SequenceEqual(new[] { b,d,c }), pane + ": Close Other excludes locked tabs");
            vm.CloseTabsToLeftCommand.Execute(c);
            Assert(tabs.SequenceEqual(new[] { b,d,c }), pane + ": Close Left excludes locked tabs");
            vm.CloseTabsToRightCommand.Execute(b);
            Assert(tabs.SequenceEqual(new[] { b,d }), pane + ": Close Right closes only unlocked tabs");
            vm.UnlockTabCommand.Execute(d); vm.CloseTabCommand.Execute(d);
            vm.UnlockTabCommand.Execute(b); vm.CloseSelectedTabCommand.Execute(null);
            Assert(tabs.Count == 1 && tabs[0] == b, pane + ": final tab rule remains intact");
        }

        var splitService = FakeService(Path.Combine(root,"locked-split.json"));
        var split = new ExplorerPageViewModel(new FileSystemService(),windowSettingsService:splitService) { IsSplitPaneEnabled=true };
        var left=Tab("Left",splitService); var right=Tab("Right",splitService);
        split.LeftPaneTabs.Add(left); split.RightPaneTabs.Add(right);
        split.SelectedLeftPaneTab=left; split.SelectedRightPaneTab=right;
        split.LockTabCommand.Execute(left); split.LockTabCommand.Execute(right);
        split.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        split.ToggleSplitPaneCommand.Execute(null);
        Assert(split.Tabs.Single()==left && split.RightPaneTabs.Single()==right && right.IsLocked, "Single retains the same dormant locked right tab");
        var singleSettings=splitService.GetSettings(); split.SaveTabSession(singleSettings); splitService.SaveSettings(singleSettings);
        var singleRestored=new ExplorerPageViewModel(new FileSystemService(),windowSettingsService:splitService);
        Invoke(singleRestored,"RestoreTabs"); Pump();
        Assert(singleRestored.Tabs.Single().IsLocked && singleRestored.RightPaneTabs.Single().IsLocked, "Restart in Single retains both panes' locks");
        singleRestored.ToggleSplitPaneCommand.Execute(null);
        Assert(singleRestored.LeftPaneTabs.Single().IsLocked && singleRestored.RightPaneTabs.Single().IsLocked, "Single restart then Split restores both locks");
        Models.AddRange(singleRestored.LeftPaneTabs.Concat(singleRestored.RightPaneTabs).Select(t=>t.ViewModel));
        split.ToggleSplitPaneCommand.Execute(null);
        Assert(split.SelectedLeftPaneTab==left && split.SelectedRightPaneTab==right, "Split/Single/Split preserves selected tab identities independently");
        split.SelectedRightPaneTab=right; split.ActivePane=2; split.CloseSelectedTabCommand.Execute(null);
        Assert(split.RightPaneTabs.Single()==right && split.LeftPaneTabs.Single()==left, "Right shortcut closes neither locked pane");

        var legacyService=FakeService(Path.Combine(root,"legacy-locks.json"));
        legacyService.GetSettings().TabPaths=new(){left.CurrentPath,right.CurrentPath,left.CurrentPath};
        legacyService.GetSettings().TabLocks=null!;
        legacyService.GetSettings().SelectedTabIndex=2;
        var legacy=new ExplorerPageViewModel(new FileSystemService(),windowSettingsService:legacyService);
        Invoke(legacy,"RestoreTabs"); Pump();
        Assert(legacy.Tabs.Count==3 && legacy.Tabs.All(t=>!t.IsLocked) && legacy.SelectedTab==legacy.Tabs[2], "Legacy session without lock data restores duplicate paths unlocked");
        Models.AddRange(legacy.Tabs.Select(t=>t.ViewModel));
    }

    private static void CheckLockPresentation(ExplorerPage page, ExplorerPageViewModel vm, string theme, TabDisplayMode mode)
    {
        var owners=Descendants<TabControl>(page).Where(t=>t.IsVisible && t.ItemsSource is ObservableCollection<ExplorerTab>).ToArray();
        foreach(var owner in owners)
        {
            var tab=(ExplorerTab)owner.SelectedItem;
            var menu=(ContextMenu)page.Resources["TabContextMenu"];
            menu.Tag=tab;
            Invoke(page,"TabContextMenu_Opened",menu,new RoutedEventArgs());
            var toggle=menu.Items.OfType<MenuItem>().Single(i=>i.Name=="ToggleTabLockMenuItem");
            Assert(Equals(toggle.Header,FastExplorer.Helpers.LocalizationHelper.GetString("LockTab")),theme+" "+mode+": unlocked context label");
            Invoke(page,"TabContextMenuItem_Click",toggle,new RoutedEventArgs()); Pump();
            Assert(tab.IsLocked && ReferenceEquals(owner.SelectedItem,tab),theme+" "+mode+": context locks shared model and keeps selection");
            Invoke(page,"TabContextMenu_Opened",menu,new RoutedEventArgs());
            Assert(Equals(toggle.Header,FastExplorer.Helpers.LocalizationHelper.GetString("UnlockTab")),theme+" "+mode+": locked context label");
            Assert(!menu.Items.OfType<MenuItem>().Single(i=>i.Name=="MoveTabToNewWindowMenuItem").IsEnabled, "Locked context disables move-to-window removal");
            var container=(TabItem)owner.ItemContainerGenerator.ContainerFromItem(tab);
            var dp=(DependencyProperty)Type.GetType("Wpf.Ui.Controls.TabViewItem, Wpf.Ui")!.GetField("IsClosableProperty")!.GetValue(null)!;
            Assert(!(bool)container.GetValue(dp),theme+" "+mode+": Top close affordance disabled for locked model");
            if(mode==TabDisplayMode.Side)
            {
                var strip=Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner));
                var list=(ListBox)strip.FindName("TabList");
                var row=(ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tab);
                Assert(Descendants<Button>(row).Single().Visibility==Visibility.Collapsed,"Locked Side close hidden");
                Assert(row.ToolTip?.ToString()==tab.TagToolTip,"Locked Side full path and tags tooltip preserved");
                Assert(Descendants<FrameworkElement>(row).Any(IsVisibleLockIcon),theme+": Side lock icon visible");
            }
            else Assert(Descendants<FrameworkElement>(container).Any(IsVisibleLockIcon),theme+": Top lock icon visible");
            vm.CloseTabCommand.Execute(tab);
            Assert(owner.Items.Contains(tab),"UI close command cannot close locked model");
            var image=new RenderTargetBitmap((int)page.ActualWidth,(int)page.ActualHeight,96,96,PixelFormats.Pbgra32);
            image.Render(page);
            var encoder=new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(image));
            using(var output=File.Create(Path.Combine(AppContext.BaseDirectory,$"tab-lock-{theme}-{mode}-{owner.Name}.png"))) encoder.Save(output);
            Invoke(page,"TabContextMenuItem_Click",toggle,new RoutedEventArgs()); Pump();
            Assert(!tab.IsLocked && (bool)container.GetValue(dp),"Unlock restores close affordance");
            CheckLockDragDrop(page, vm, owner, mode);
            CheckTabDoubleClick(page, vm, owner, mode);
            CheckTabActions(page, vm, owner, mode);
            CheckDragBoundaryGaps(page, vm, owner, mode);
        }
    }

    private static void CheckLockDragDrop(ExplorerPage page, ExplorerPageViewModel vm, TabControl owner, TabDisplayMode mode)
    {
        var tabs=(ObservableCollection<ExplorerTab>)owner.ItemsSource;
        var original=(ExplorerTab)owner.SelectedItem;
        var service=(WindowSettingsService)GetField(vm,"_windowSettingsService")!;
        var a=Tab("Locked A",service); var b=Tab("Locked B",service); var c=Tab("Normal C",service);
        tabs.Add(a); tabs.Add(b); tabs.Add(c);
        vm.LockTabCommand.Execute(a); vm.LockTabCommand.Execute(b); Pump();
        owner.SetCurrentValue(TabControl.SelectedItemProperty,c); Pump();
        vm.LockTabCommand.Execute(c); Pump();
        Assert(ReferenceEquals(owner.SelectedItem,c) && tabs[2]==c,"Selected tab lock relocation works in actual WPF layout");
        vm.UnlockTabCommand.Execute(c); Pump();
        Assert(ReferenceEquals(owner.SelectedItem,c) && tabs[2]==c,"Selected tab unlock retains selection in actual WPF layout");
        var constructor=typeof(DragEventArgs).GetConstructors(System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.Public|System.Reflection.BindingFlags.NonPublic)
            .Single(ctor=>ctor.GetParameters().Length==5);
        void Drop(ExplorerTab dragged, ExplorerTab target, bool allowed)
        {
            FrameworkElement dropElement;
            FrameworkElement targetElement;
            object receiver;
            string format;
            if(mode==TabDisplayMode.Side)
            {
                receiver=Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner));
                var list=(ListBox)((SideTabStrip)receiver).FindName("TabList");
                dropElement=list;
                targetElement=(ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(target);
                format="FastExplorer.SideTabReorder";
            }
            else
            {
                receiver=page; dropElement=owner;
                targetElement=(TabItem)owner.ItemContainerGenerator.ContainerFromItem(target);
                SetField(page,"_draggedTab",dragged);
                SetField(page,"_draggedTabItem",owner.ItemContainerGenerator.ContainerFromItem(dragged));
                format="FastExplorer.PaneTabMove";
            }
            var location=targetElement.TranslatePoint(new Point(2,2),dropElement);
            var args=(DragEventArgs)constructor.Invoke(new object[]{new DataObject(format,dragged),System.Windows.DragDropKeyStates.None,
                DragDropEffects.Move,dropElement,location});
            args.RoutedEvent=UIElement.DragOverEvent; args.Source=targetElement;
            Invoke(receiver,mode==TabDisplayMode.Side?"Tabs_DragOver":"TabControl_DragOver",dropElement,args);
            Assert((args.Effects==DragDropEffects.Move)==allowed,mode+": drag cursor respects lock boundary");
            var before=tabs.ToArray();
            args.RoutedEvent=UIElement.DropEvent;
            Invoke(receiver,mode==TabDisplayMode.Side?"Tabs_Drop":"TabControl_Drop",dropElement,args); Pump();
            Assert(allowed?!tabs.SequenceEqual(before):tabs.SequenceEqual(before),mode+": actual drop respects lock group");
            SetField(page,"_draggedTab",null); SetField(page,"_draggedTabItem",null);
        }
        Drop(b,a,true);
        Drop(original,c,true);
        Drop(a,c,false);
        Drop(c,a,false);
        if(mode==TabDisplayMode.Side)
        {
            var many=Enumerable.Range(0,24).Select(i=>Tab("Scroll " + i,service)).ToArray();
            foreach(var item in many) tabs.Add(item);
            var last=many[^1];
            owner.SetCurrentValue(TabControl.SelectedItemProperty,last); Pump();
            var strip=Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner));
            var list=(ListBox)strip.FindName("TabList");
            list.ScrollIntoView(last); Pump();
            vm.LockTabCommand.Execute(last); Pump();
            strip=Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner));
            list=(ListBox)strip.FindName("TabList");
            var row=(ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(last);
            double y=row.TranslatePoint(new Point(),list).Y;
            Assert(ReferenceEquals(owner.SelectedItem,last) && y>=-1 && y+row.ActualHeight<=list.ActualHeight+1,
                "Selected side tab is visible after locking from the bottom of a long list");
            foreach(var item in many) tabs.Remove(item);
        }
        foreach(var added in new[]{a,b,c}) tabs.Remove(added);
        owner.SetCurrentValue(TabControl.SelectedItemProperty,original); Pump();
    }

    private static bool IsVisibleLockIcon(FrameworkElement element) => element.IsVisible &&
        element.GetType().Name=="SymbolIcon" && element.GetType().GetProperty("Symbol")!.GetValue(element)?.ToString()=="LockClosed20";
}
