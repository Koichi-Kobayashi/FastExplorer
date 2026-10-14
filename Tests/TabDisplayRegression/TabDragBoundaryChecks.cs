using System.Collections.ObjectModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckDragBoundaryGaps(ExplorerPage page, ExplorerPageViewModel vm, TabControl owner, TabDisplayMode mode)
    {
        var tabs=(ObservableCollection<ExplorerTab>)owner.ItemsSource;
        var selected=owner.SelectedItem;
        var service=(WindowSettingsService)GetField(vm,"_windowSettingsService")!;
        var a=Tab("L-A",service); var b=Tab("L-B",service);
        var c=Tab("N-C",service); var d=Tab("N-D",service);
        foreach(var tab in new[]{a,b,c,d}) tabs.Add(tab);
        vm.LockTabCommand.Execute(a); vm.LockTabCommand.Execute(b); Pump();
        FrameworkElement surface;
        object receiver;
        string format;
        FrameworkElement Container(ExplorerTab tab) => mode==TabDisplayMode.Top
            ? (TabItem)owner.ItemContainerGenerator.ContainerFromItem(tab)
            : (ListBoxItem)((ListBox)surface).ItemContainerGenerator.ContainerFromItem(tab);
        if(mode==TabDisplayMode.Top) { surface=owner; receiver=page; format="FastExplorer.PaneTabMove"; }
        else
        {
            var strip=Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner));
            surface=(ListBox)strip.FindName("TabList"); receiver=strip; format="FastExplorer.SideTabReorder";
        }
        if(mode==TabDisplayMode.Side)
            foreach(var tab in new[]{a,b,c,d}) Container(tab).Margin=new Thickness(0,2,0,2);
        surface.UpdateLayout(); Pump();
        var constructor=typeof(DragEventArgs).GetConstructors(BindingFlags.Instance|BindingFlags.Public|BindingFlags.NonPublic)
            .Single(ctor=>ctor.GetParameters().Length==5);
        void Check(ExplorerTab dragged, ExplorerTab first, ExplorerTab second, bool allowed)
        {
            var firstRow=Container(first); var secondRow=Container(second);
            var start=firstRow.TranslatePoint(new Point(),surface);
            var end=secondRow.TranslatePoint(new Point(),surface);
            double firstEdge=mode==TabDisplayMode.Top?start.X+firstRow.ActualWidth:start.Y+firstRow.ActualHeight;
            double secondEdge=mode==TabDisplayMode.Top?end.X:end.Y;
            Assert(secondEdge>=firstEdge-0.1,mode+": regression fixture samples consecutive tab borders and intervening space");
            foreach(double axis in new[]{firstEdge-0.5,(firstEdge+secondEdge)/2,secondEdge+0.5})
            {
                var location=mode==TabDisplayMode.Top?new Point(axis,start.Y+firstRow.ActualHeight/2):new Point(start.X+firstRow.ActualWidth/2,axis);
                SetField(page,"_draggedTab",dragged);
                SetField(page,"_draggedTabItem",owner.ItemContainerGenerator.ContainerFromItem(dragged));
                var args=(DragEventArgs)constructor.Invoke(new object[]{new DataObject(format,dragged),DragDropKeyStates.None,DragDropEffects.Move,surface,location});
                // A panel, border or empty gap is the source: no TabItem/ListBoxItem ancestor.
                args.RoutedEvent=UIElement.DragOverEvent; args.Source=surface;
                Invoke(receiver,mode==TabDisplayMode.Top?"TabControl_DragOver":"Tabs_DragOver",surface,args);
                Assert(args.Handled && args.Effects==(allowed?DragDropEffects.Move:DragDropEffects.None),mode+": cursor remains consistent across tab edge and empty boundary gap");
                if(!allowed)
                {
                    var before=tabs.ToArray(); args.RoutedEvent=UIElement.DropEvent;
                    Invoke(receiver,mode==TabDisplayMode.Top?"TabControl_Drop":"Tabs_Drop",surface,args); Pump();
                    Assert(args.Effects==DragDropEffects.None && tabs.SequenceEqual(before),mode+": dropping in a forbidden boundary gap cannot cross lock groups");
                }
            }
        }
        Check(c,a,b,false); Check(a,a,b,true);
        Check(c,c,d,true); Check(a,c,d,false);
        if(mode==TabDisplayMode.Side)
        {
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
            SetField(page,"_draggedTab",c);
            SetField(page,"_draggedTabItem",owner.ItemContainerGenerator.ContainerFromItem(c));
            SetField(page,"_isTabDragging",true);
            SetField(receiver,"_dragTab",c);
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            var strip=Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner));
            receiver=strip; surface=(ListBox)strip.FindName("TabList");
            Assert(GetField(page,"_draggedTab")==null && GetField(page,"_draggedTabItem")==null && !(bool)GetField(page,"_isTabDragging")!,
                "Top-to-Side change clears the previous Top drag session");
            Assert(GetField(strip,"_dragTab")==null,"Top-to-Side change clears the pending Side gesture");
            Check(c,a,b,false); Check(c,c,d,true);
        }
        // Nested title ScrollViewers/buttons can handle the bubbling drag event first.
        // The preview route must claim tab drags before any such child handler runs.
        foreach(var (dragged,target,allowed) in new[]{(c,a,false),(d,c,true)})
        {
            foreach(var source in new FrameworkElement[]{Container(target),
                Descendants<TextBlock>(Container(target)).First(t=>t.GetBindingExpression(TextBlock.TextProperty)?.ParentBinding.Path?.Path=="Title"),
                Descendants<TabActionArea>(Container(target)).Single()})
            {
                bool childCalled=false;
                DragEventHandler reject=(s,e)=>{childCalled=true; e.Effects=DragDropEffects.None; e.Handled=true;};
                source.AddHandler(UIElement.DragOverEvent,reject);
                try
                {
                    // A previous Top gesture must not intercept a later Side drag.
                    SetField(page,"_draggedTab",dragged);
                    SetField(page,"_draggedTabItem",owner.ItemContainerGenerator.ContainerFromItem(dragged));
                    var location=source.TranslatePoint(new Point(source.ActualWidth/2,source.ActualHeight/2),surface);
                    foreach(var routed in new[]{UIElement.PreviewDragEnterEvent,UIElement.PreviewDragOverEvent})
                    {
                        var args=(DragEventArgs)constructor.Invoke(new object[]{new DataObject(format,dragged),DragDropKeyStates.None,DragDropEffects.Move,surface,location});
                        args.RoutedEvent=routed; args.Source=source; source.RaiseEvent(args);
                        if(!args.Handled) { args.RoutedEvent=UIElement.DragOverEvent; source.RaiseEvent(args); }
                        Assert(args.Handled && !childCalled && args.Effects==(allowed?DragDropEffects.Move:DragDropEffects.None),
                            mode+": preview routing keeps tab cursor consistent over nested title and action elements");
                    }
                    if(!allowed)
                    {
                        var before=tabs.ToArray();
                        var drop=(DragEventArgs)constructor.Invoke(new object[]{new DataObject(format,dragged),DragDropKeyStates.None,DragDropEffects.Move,surface,location});
                        drop.RoutedEvent=UIElement.PreviewDropEvent; drop.Source=source; source.RaiseEvent(drop); Pump();
                        Assert(drop.Handled && drop.Effects==DragDropEffects.None && tabs.SequenceEqual(before),mode+": preview drop rejects locked-region insertion over child controls");
                    }
                }
                finally { source.RemoveHandler(UIElement.DragOverEvent,reject); }
            }
        }
        SetField(page,"_draggedTab",null); SetField(page,"_draggedTabItem",null);
        if(mode==TabDisplayMode.Top && vm.IsSplitPaneEnabled && owner.Name=="LeftPaneTabControl")
        {
            var right=Descendants<TabControl>(page).Single(t=>t.Name=="RightPaneTabControl");
            var rightSelected=right.SelectedItem;
            var rightLocked=Tab("R-L",service); var rightNormal=Tab("R-N",service);
            vm.RightPaneTabs.Add(rightLocked); vm.RightPaneTabs.Add(rightNormal);
            vm.LockTabCommand.Execute(rightLocked); Pump();
            void Cross(ExplorerTab dragged, TabControl from, TabControl to, ExplorerTab target, bool allowed, bool divider = false)
            {
                SetField(page,"_draggedTab",dragged);
                SetField(page,"_draggedTabItem",from.ItemContainerGenerator.ContainerFromItem(dragged));
                var targetRow=divider ? (FrameworkElement)page.FindName("SplitPaneGridSplitter")
                    : (FrameworkElement)to.ItemContainerGenerator.ContainerFromItem(target);
                FrameworkElement eventSurface=divider?targetRow:to;
                var location=targetRow.TranslatePoint(divider?new Point(targetRow.ActualWidth/2,8):new Point(2,2),eventSurface);
                var data=new DataObject("FastExplorer.PaneTabMove",dragged);
                var over=(DragEventArgs)constructor.Invoke(new object[]{data,DragDropKeyStates.None,DragDropEffects.Move,eventSurface,location});
                over.RoutedEvent=UIElement.PreviewDragEnterEvent; over.Source=targetRow; targetRow.RaiseEvent(over);
                Assert(over.Handled && over.Effects==(allowed?DragDropEffects.Move:DragDropEffects.None),"Top cross-pane drag enter, including divider, respects lock groups");
                over.Handled=false;
                over.RoutedEvent=UIElement.PreviewDragOverEvent; over.Source=targetRow; targetRow.RaiseEvent(over);
                Assert(over.Handled && over.Effects==(allowed?DragDropEffects.Move:DragDropEffects.None),"Top cross-pane preview cursor respects lock groups");
                var drop=(DragEventArgs)constructor.Invoke(new object[]{data,DragDropKeyStates.None,over.Effects,eventSurface,location});
                drop.RoutedEvent=UIElement.PreviewDropEvent; drop.Source=targetRow; targetRow.RaiseEvent(drop); Pump();
                Assert(drop.Handled && (allowed?to.Items.Contains(dragged) && !from.Items.Contains(dragged):from.Items.Contains(dragged) && !to.Items.Contains(dragged)),
                    "Top cross-pane preview drop preserves existing transfer and lock boundary rules");
                SetField(page,"_draggedTab",null); SetField(page,"_draggedTabItem",null);
            }
            Cross(c,owner,right,rightLocked,true);
            Assert(vm.RightPaneTabs.TakeWhile(t=>t.IsLocked).Count()==vm.RightPaneTabs.IndexOf(c),
                "Normal cross-pane drop over a locked header enters the start of the normal region in a mixed pane");
            Cross(c,right,owner,d,true);
            Cross(a,owner,right,rightNormal,false);
            Cross(c,owner,right,rightNormal,true); Cross(c,right,owner,d,true);
            Cross(c,owner,right,rightNormal,true,true); Cross(c,right,owner,d,true,true);
            Cross(a,owner,right,rightLocked,true); Cross(a,right,owner,b,true);
            var rightChanged=vm.RightPaneTabs.Where(t=>!t.IsLocked).ToArray();
            foreach(var tab in rightChanged) vm.LockTabCommand.Execute(tab);
            Pump();
            Cross(c,owner,right,rightLocked,true,true);
            Assert(vm.RightPaneTabs[^1]==c && !c.IsLocked,"Normal tab starts the normal region after all locked destination tabs");
            Cross(c,right,owner,d,true);
            var leftChanged=tabs.Where(t=>!t.IsLocked).ToArray();
            foreach(var tab in leftChanged) vm.LockTabCommand.Execute(tab);
            vm.UnlockTabCommand.Execute(rightNormal); Pump();
            Cross(rightNormal,right,owner,b,true,true);
            Assert(tabs[^1]==rightNormal && !rightNormal.IsLocked,"Reverse transfer to an all-locked pane also starts its normal region");
            Cross(rightNormal,owner,right,rightLocked,true);
            foreach(var tab in leftChanged) vm.UnlockTabCommand.Execute(tab);
            foreach(var tab in rightChanged) vm.UnlockTabCommand.Execute(tab);
            Pump();
            vm.RightPaneTabs.Remove(rightLocked); vm.RightPaneTabs.Remove(rightNormal);
            right.SetCurrentValue(TabControl.SelectedItemProperty,rightSelected); Pump();
            var divider=(FrameworkElement)page.FindName("SplitPaneGridSplitter");
            foreach(var routed in new[]{UIElement.PreviewDragEnterEvent,UIElement.PreviewDragOverEvent,UIElement.PreviewDropEvent})
            {
                var args=(DragEventArgs)constructor.Invoke(new object[]{new DataObject(DataFormats.FileDrop,new[]{"C:\\divider-test.txt"}),DragDropKeyStates.None,DragDropEffects.Copy|DragDropEffects.Move,divider,new Point(2,8)});
                args.RoutedEvent=routed; args.Source=divider; divider.RaiseEvent(args);
                Assert(args.Handled && args.Effects==DragDropEffects.None,"Divider does not accept file drops or advertise an unperformed file transfer");
            }
        }
        foreach(var tab in new[]{a,b,c,d}) tabs.Remove(tab);
        owner.SetCurrentValue(TabControl.SelectedItemProperty,selected); Pump();
    }
}
