using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckTabDoubleClick(ExplorerPage page, ExplorerPageViewModel vm, TabControl owner, TabDisplayMode mode)
    {
        var tabs=(ObservableCollection<ExplorerTab>)owner.ItemsSource;
        var original=(ExplorerTab)owner.SelectedItem;
        var service=(WindowSettingsService)GetField(vm,"_windowSettingsService")!;
        var first=Tab("Double click first",service);
        var target=Tab("Double click target",service);
        tabs.Add(first); tabs.Add(target);
        owner.SetCurrentValue(TabControl.SelectedItemProperty,target); Pump();

        FrameworkElement Container() => mode==TabDisplayMode.Top
            ? (TabItem)owner.ItemContainerGenerator.ContainerFromItem(target)
            : (ListBoxItem)((ListBox)Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner)).FindName("TabList"))
                .ItemContainerGenerator.ContainerFromItem(target);
        FrameworkElement Body() => Descendants<TextBlock>(Container()).First(t=>
            t.GetBindingExpression(TextBlock.TextProperty)?.ParentBinding.Path?.Path=="Title");
        MouseButtonEventArgs Press(FrameworkElement source, int count)
        {
            var args=new MouseButtonEventArgs(Mouse.PrimaryDevice,Environment.TickCount,MouseButton.Left)
                { RoutedEvent=Mouse.PreviewMouseDownEvent,Source=source };
            typeof(MouseButtonEventArgs).GetProperty(nameof(MouseButtonEventArgs.ClickCount))!.SetValue(args,count);
            source.RaiseEvent(args);
            Pump(); return args;
        }

        Press(Body(),1);
        Assert(!target.IsLocked && tabs[^1]==target,mode+": single click does not toggle lock");
        if(mode==TabDisplayMode.Top)
        {
            Body().RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice,Environment.TickCount,MouseButton.Left)
                {RoutedEvent=Mouse.PreviewMouseUpEvent});
            Pump();
            Assert(GetField(page,"_draggedTab")==null && Mouse.Captured!=Container(),"Top single click releases capture in both pane modes");
        }
        var doubleClick=Press(Body(),2);
        Assert(doubleClick.Handled && target.IsLocked && tabs[0]==target && owner.SelectedItem==target,
            mode+": header double click locks and relocates selected tab once");
        Assert(mode==TabDisplayMode.Top?GetField(page,"_draggedTab")==null:
            GetField(Descendants<SideTabStrip>(page).Single(s=>ReferenceEquals(s.Owner,owner)),"_dragTab")==null,
            mode+": double click cancels pending tab drag");
        var saved=new WindowSettings(); vm.SaveTabSession(saved);
        var savedLocks=owner.Name=="RightPaneTabControl"?saved.RightPaneTabLocks:vm.IsSplitPaneEnabled?saved.LeftPaneTabLocks:saved.TabLocks;
        Assert(savedLocks.Count==tabs.Count && savedLocks[0],mode+": double-click lock is part of the existing session snapshot");
        var lockIcon=Descendants<FrameworkElement>(Container()).Single(IsVisibleLockIcon);
        Press(lockIcon,2);
        Assert(target.IsLocked && tabs[0]==target,mode+": lock icon double click does not unlock");
        Press(Descendants<TabActionArea>(Container()).Single(),2);
        Assert(target.IsLocked,mode+": fixed action area double click does not unlock");

        // Include native buttons, toggle/menu buttons and text children of those controls.
        foreach(var button in new ButtonBase[]{new Button(),new ToggleButton()})
        {
            var text=new TextBlock{Text="Action"}; button.Content=text;
            DependencyObject parent=Body();
            while(parent is not Panel) parent=System.Windows.Media.VisualTreeHelper.GetParent(parent);
            var panel=(Panel)parent;
            panel.Children.Add(button); panel.UpdateLayout();
            Press(button,2); Press(text,2);
            Assert(target.IsLocked && tabs[0]==target,mode+": operation button and text double clicks do not unlock");
            panel.Children.Remove(button);
        }
        Press(Body(),2);
        Assert(!target.IsLocked && tabs[0]==target && owner.SelectedItem==target,mode+": header double click unlocks to start of normal group");
        var close=Descendants<ButtonBase>(Container()).FirstOrDefault();
        Assert(close!=null,mode+": unlocked header offers a close button");
        Press(close!,2);
        var closeChild=Descendants<FrameworkElement>(close!).FirstOrDefault(t=>t is TextBlock or AccessText or ContentPresenter);
        if(closeChild!=null) Press(closeChild,2);
        Assert(!target.IsLocked && tabs[0]==target,mode+": close button double click does not lock");
        tabs.Remove(first); tabs.Remove(target);
        owner.SetCurrentValue(TabControl.SelectedItemProperty,original); Pump();
    }
}
