using System.Collections.ObjectModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void SetTabHover(UIElement element, bool value)
    {
        var key=(DependencyPropertyKey)typeof(UIElement).GetField("IsMouseOverPropertyKey",BindingFlags.Static|BindingFlags.NonPublic)!.GetValue(null)!;
        var write=typeof(UIElement).GetMethod("WriteFlag",BindingFlags.Instance|BindingFlags.NonPublic)!;
        write.Invoke(element,new[]{Enum.Parse(write.GetParameters()[0].ParameterType,"IsMouseOverCache"),(object)value});
        element.SetValue(key,value); Pump();
    }

    private static void CheckTabActions(ExplorerPage page, ExplorerPageViewModel vm, TabControl owner, TabDisplayMode mode)
    {
        var tabs=(ObservableCollection<ExplorerTab>)owner.ItemsSource;
        var original=(ExplorerTab)owner.SelectedItem;
        var target=Tab("Action area title",(WindowSettingsService)GetField(vm,"_windowSettingsService")!);
        tabs.Add(target); owner.SetCurrentValue(TabControl.SelectedItemProperty,target); Pump();
        FrameworkElement Container() => mode==TabDisplayMode.Top
            ? (TabItem)owner.ItemContainerGenerator.ContainerFromItem(target)
            : (ListBoxItem)((ListBox)Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner)).FindName("TabList")).ItemContainerGenerator.ContainerFromItem(target);
        var dimensions=new List<(double Width,double TitleX,double ActionX)>();
        void Check(bool locked, bool selected, bool hover)
        {
            if(locked!=target.IsLocked) vm.ToggleTabLockCommand.Execute(target);
            owner.SetCurrentValue(TabControl.SelectedItemProperty,selected?target:original); Pump();
            var row=Container(); SetTabHover(row,hover);
            var close=Descendants<ButtonBase>(row).Single();
            var icon=Descendants<FrameworkElement>(row).Single(e=>e.GetType().Name=="SymbolIcon" && e.GetType().GetProperty("Symbol")!.GetValue(e)?.ToString()=="LockClosed20");
            bool showClose=!locked && (mode==TabDisplayMode.Side || selected || hover);
            Assert(close.IsVisible==showClose && (!showClose || close.Opacity==1),$"{mode}: close expected={showClose}, actual={close.IsVisible}, visibility={close.Visibility}, opacity={close.Opacity}, hostVisibility={((FrameworkElement)VisualTreeHelper.GetParent(close)).Visibility}, rowVisible={row.IsVisible}, data={row.DataContext}, hostData={((FrameworkElement)VisualTreeHelper.GetParent(close)).DataContext}, canClose={target.CanClose}, selectedActual={owner.SelectedItem==target}, rowSelected={(row is TabItem ti?ti.IsSelected:((ListBoxItem)row).IsSelected)}, locked={locked}, selected={selected}, hover={hover}");
            Assert(icon.IsVisible==locked,$"{mode}: lock icon follows lock state regardless of selection/hover");
            if(mode==TabDisplayMode.Top && !showClose)
                Assert(((Grid)((TabItem)row).Template.FindName("CloseButtonHost",row)).Visibility==Visibility.Hidden,"Invisible Top close host is hidden rather than transparent");
            var title=Descendants<TextBlock>(row).First(t=>t.GetBindingExpression(TextBlock.TextProperty)?.ParentBinding.Path?.Path=="Title");
            var action=Descendants<TabActionArea>(row).Single();
            Assert(Math.Abs(action.ActualWidth-24)<0.1,$"{mode}: action area reserves 24px");
            dimensions.Add((row.ActualWidth,title.TranslatePoint(new Point(),row).X,action.TranslatePoint(new Point(),row).X));
            if(mode==TabDisplayMode.Top)
                Assert(ReferenceEquals(VisualTreeHelper.GetParent(close),((TabItem)row).Template.FindName("CloseButtonHost",row)),"Top close stays inside the visibility host");
        }
        // Cases 1-8, including selected/nonselected locking and both hover transitions.
        Check(false,true,false); Check(false,false,true); Check(false,false,false);
        Check(true,true,false); Check(true,true,true); Check(true,false,true); Check(true,false,false);
        Check(false,false,false); Check(false,false,true); Check(false,false,false); Check(false,true,false);
        Assert(dimensions.All(d=>Math.Abs(d.Width-dimensions[0].Width)<0.1 && Math.Abs(d.TitleX-dimensions[0].TitleX)<0.1 && Math.Abs(d.ActionX-dimensions[0].ActionX)<0.1),mode+": title/width/action position stay fixed across all close/lock/hover states");
        // Real template and event wiring must still close the intended unlocked tab.
        var button=Descendants<ButtonBase>(Container()).Single();
        ClickButtonWithDiagnostics((Button)button,true); Pump();
        Assert(!tabs.Contains(target) && tabs.Contains(original),mode+": action button closes the correct tab through existing close handling");
        owner.SetCurrentValue(TabControl.SelectedItemProperty,original); Pump();
        if (mode == TabDisplayMode.Top)
        {
            // Exercise the new TabView events against the real page and bound model collection.
            Assert(owner.GetType().FullName == "Wpf.Ui.Controls.TabView", "Actual pane uses TabView");
            var before = tabs.ToArray();
            var add = (Button)owner.Template.FindName("PART_AddButton", owner);
            Assert(add.IsVisible, "TabView plus button is available in Top mode");
            ClickButtonWithDiagnostics(add, true); Pump();
            Assert(tabs.Count == before.Length + 1 && before.All(tabs.Contains),
                "TabView plus adds exactly one model to the correct pane");
            var added = (ExplorerTab)owner.SelectedItem;
            Assert(!before.Contains(added), "TabView plus selects the new model");
            var addedContainer = (TabItem)owner.ItemContainerGenerator.ContainerFromItem(added);
            vm.ToggleTabLockCommand.Execute(added); Pump();
            Invoke(addedContainer, "OnCloseRequested"); Pump();
            Assert(tabs.Contains(added), "TabView close request respects the locked model");
            vm.ToggleTabLockCommand.Execute(added); Pump();
            Invoke(addedContainer, "OnCloseRequested"); Pump();
            Assert(tabs.SequenceEqual(before), "TabView close event removes only the new model");
            owner.SetCurrentValue(TabControl.SelectedItemProperty,original); Pump();
        }
    }
}
