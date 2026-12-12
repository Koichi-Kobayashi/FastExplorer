using System.Collections.ObjectModel;
using System.IO;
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

    private static void CheckSideCloseAppearance(ListBoxItem row, Button close)
    {
        var glyph = (ContentPresenter)close.Template.FindName("CloseGlyph", close);
        var surface = (Border)close.Template.FindName("CloseBackground", close);
        var highlight = (Brush)close.FindResource("SubtleFillColorSecondaryBrush");
        Assert(close.Focusable && close.IsTabStop && glyph.Opacity == 0 && Equals(surface.Background, Brushes.Transparent),
            "Idle side-tab close button remains keyboard-accessible and has no visible background or glyph");
        SetTabHover(row, true);
        Assert(glyph.Opacity == 1 && Equals(surface.Background, Brushes.Transparent),
            "Hovering the row reveals the glyph without a button background");
        SetTabHover(close, true);
        Assert(glyph.Opacity == 1 && Equals(surface.Background, highlight), "Hovering the button reveals its background");
        SetTabHover(close, false);
        SetTabHover(row, false);

        var focusKey = (DependencyPropertyKey)typeof(UIElement)
            .GetField("IsKeyboardFocusedPropertyKey", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        close.SetValue(focusKey, true);
        Assert(glyph.Opacity == 1 && Equals(surface.Background, highlight), "Keyboard focus reveals the glyph and background");
        close.ClearValue(focusKey);
        Assert(glyph.Opacity == 0 && Equals(surface.Background, Brushes.Transparent), "The button returns to its idle appearance after focus leaves");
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
            double expectedWidth = mode == TabDisplayMode.Side ? 22 : 24;
            Assert(Math.Abs(action.ActualWidth - expectedWidth) < 0.1,
                $"{mode}: action area reserves {expectedWidth} DIPs, actual {action.ActualWidth}");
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
            Assert(owner is Wpf.Ui.Controls.TabView, "Actual pane uses TabView");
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
        var insertionSettings = (WindowSettingsService)GetField(vm, "_windowSettingsService")!;
        var savedPosition = insertionSettings.GetSettings().SideTabInsertionPosition;
        try
        {
            foreach (var position in new[] { SideTabInsertionPosition.End, SideTabInsertionPosition.AfterSelected })
            {
                insertionSettings.SetSideTabInsertionPosition(position);
                CheckTabCopyActions(page, vm, owner, mode);
            }
        }
        finally { insertionSettings.SetSideTabInsertionPosition(savedPosition); }
        CheckGroupCloseSelection(page, vm, owner, mode);
    }

    private static void CheckGroupCloseSelection(ExplorerPage page, ExplorerPageViewModel vm, TabControl owner, TabDisplayMode mode)
    {
        var tabs = (ObservableCollection<ExplorerTab>)owner.ItemsSource;
        var original = owner.SelectedItem;
        var before = tabs.ToArray();
        var grouped = (Wpf.Ui.Controls.TabView)owner;
        var definitions = grouped.TabGroups!.ToArray();
        var service = (WindowSettingsService)GetField(vm, "_windowSettingsService")!;
        var left = Tab("Same group left", service);
        var outside = Tab("repos outside group", service);
        var middle = Tab("Selected group tab", service);
        var right = Tab("Home in same group", service);
        var end = Tab("Outside to the right", service);
        foreach (var tab in new[] { left, outside, middle, right, end }) tabs.Add(tab);
        Assert(grouped.TryCreateTabGroup(left, out var group) && grouped.TryAssignTabToGroup(middle, group!.Id)
            && grouped.TryAssignTabToGroup(right, group.Id), mode + ": prepare grouped close-selection scenario"); Pump();
        void CloseButton(ExplorerTab tab)
        {
            owner.SetCurrentValue(TabControl.SelectedItemProperty, tab); Pump();
            FrameworkElement row = mode == TabDisplayMode.Top ? (FrameworkElement)owner.ItemContainerGenerator.ContainerFromItem(tab)
                : (FrameworkElement)((ListBox)Descendants<SideTabStrip>(page).Single(s => s.IsVisible && ReferenceEquals(s.Owner, owner)).FindName("TabList")).ItemContainerGenerator.ContainerFromItem(tab);
            ClickButtonWithDiagnostics(Descendants<Button>(row).Single(), true); Pump();
            Assert(!tabs.Contains(tab), mode + ": actual close button removes the intended group member");
        }
        try
        {
            CloseButton(middle);
            Assert(ReferenceEquals(owner.SelectedItem, right), mode + ": closing selected group member chooses its right group neighbor instead of repos");
            CloseButton(right);
            Assert(ReferenceEquals(owner.SelectedItem, left), mode + ": closing the last group member position prefers its left group neighbor over outside tabs");
            owner.SetCurrentValue(TabControl.SelectedItemProperty, end); Pump();
            vm.CloseTabCommand.Execute(outside); Pump();
            Assert(ReferenceEquals(owner.SelectedItem, end), mode + ": closing a nonselected tab preserves the active tab");
            CloseButton(left);
            Assert(ReferenceEquals(owner.SelectedItem, end), mode + ": closing the only remaining group member falls back to its next outside neighbor");
        }
        finally
        {
            foreach (var tab in tabs.Except(before).ToArray()) vm.CloseTabCommand.Execute(tab);
            foreach (var definition in grouped.TabGroups!.Except(definitions).ToArray()) grouped.TryRemoveTabGroup(definition);
            owner.SetCurrentValue(TabControl.SelectedItemProperty, original); Pump();
        }
    }

    private static void CheckTabCopyActions(ExplorerPage page, ExplorerPageViewModel vm, TabControl owner, TabDisplayMode mode)
    {
        var tabs = (ObservableCollection<ExplorerTab>)owner.ItemsSource;
        var original = owner.SelectedItem;
        var before = tabs.ToArray();
        var service = (WindowSettingsService)GetField(vm, "_windowSettingsService")!;
        var folder = Path.Combine(Path.GetDirectoryName((string)GetField(service, "_settingsFilePath")!)!, "copy-" + owner.Name + "-" + mode);
        Directory.CreateDirectory(folder);
        var source = Tab("Copy source", service); source.CurrentPath = folder;
        var other = Tab("Different source", service); other.CurrentPath = Path.GetDirectoryName(folder)!;
        tabs.Add(source); tabs.Add(other);
        Button Plus()
        {
            if (mode == TabDisplayMode.Top) return (Button)owner.Template.FindName("PART_AddButton", owner);
            var strip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible && ReferenceEquals(s.Owner, owner));
            return (Button)strip.FindName("AddTabButton");
        }
        void CheckCopy(ExplorerTab added, string path, string action)
        {
            Assert(!ReferenceEquals(added, source) && !ReferenceEquals(added.ViewModel, source.ViewModel) && added.Id != source.Id,
                mode + ": " + action + " creates an independent tab and view model");
            Assert(added.CurrentPath == path && added.ViewModel.CurrentPath == path && !added.ViewModel.IsHomePage,
                mode + ": " + action + " opens the source location rather than Home");
            Assert(tabs.Contains(added) && ReferenceEquals(owner.SelectedItem, added), mode + ": " + action + " selects the new tab in the source pane");
            bool sidePlus = mode == TabDisplayMode.Side && action.StartsWith("plus") &&
                service.GetSettings().SideTabInsertionPosition == SideTabInsertionPosition.End;
            int expected = sidePlus ? tabs.Count - 1 : source.IsLocked ? tabs.Where(t => t.GroupId == source.GroupId && t.IsLocked).Max(t => tabs.IndexOf(t)) + 1 : tabs.IndexOf(source) + 1;
            Assert(tabs.IndexOf(added) == expected && added.GroupId == (sidePlus ? null : source.GroupId) && !added.IsLocked,
                mode + ": " + action + " follows the side append or existing copy membership and lock rules");
            vm.CloseTabCommand.Execute(added); Pump();
        }
        try
        {
            owner.SetCurrentValue(TabControl.SelectedItemProperty, source); Pump();
            // A restored tab may already have path metadata while its content has no path yet.
            source.ViewModel.CurrentPath = string.Empty;
            ClickButtonWithDiagnostics(Plus(), true); Pump();
            CheckCopy((ExplorerTab)owner.SelectedItem, folder, "plus");

            owner.SetCurrentValue(TabControl.SelectedItemProperty, other); Pump();
            FrameworkElement row = mode == TabDisplayMode.Top ? (FrameworkElement)owner.ItemContainerGenerator.ContainerFromItem(source)
                : (FrameworkElement)((ListBox)Descendants<SideTabStrip>(page).Single(s => s.IsVisible && ReferenceEquals(s.Owner, owner)).FindName("TabList")).ItemContainerGenerator.ContainerFromItem(source);
            var menu = row.ContextMenu;
            menu.PlacementTarget = row; menu.IsOpen = true; Pump();
            var duplicate = menu.Items.OfType<MenuItem>().Single(i => i.Name == "DuplicateTabMenuItem");
            duplicate.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent)); menu.IsOpen = false; Pump();
            CheckCopy((ExplorerTab)owner.SelectedItem, folder, "right-click duplicate of a nonselected tab");

            var grouped = (Wpf.Ui.Controls.TabView)owner;
            var definitions = grouped.TabGroups!.ToArray();
            Assert(grouped.TryCreateTabGroup(source, out var group) && grouped.TryAssignTabToGroup(other, group!.Id), mode + ": create copy-placement test group"); Pump();
            try
            {
                foreach (bool locked in new[] { false, true })
                {
                    if (locked) { vm.LockTabCommand.Execute(source); vm.LockTabCommand.Execute(other); Pump(); }
                    owner.SetCurrentValue(TabControl.SelectedItemProperty, source); Pump();
                    ClickButtonWithDiagnostics(Plus(), true); Pump();
                    CheckCopy((ExplorerTab)owner.SelectedItem, folder, locked ? "plus after locked region" : "plus inside group");
                    owner.SetCurrentValue(TabControl.SelectedItemProperty, other); Pump();
                    row = mode == TabDisplayMode.Top ? (FrameworkElement)owner.ItemContainerGenerator.ContainerFromItem(source)
                        : (FrameworkElement)((ListBox)Descendants<SideTabStrip>(page).Single(s => s.IsVisible && ReferenceEquals(s.Owner, owner)).FindName("TabList")).ItemContainerGenerator.ContainerFromItem(source);
                    menu = row.ContextMenu; menu.PlacementTarget = row; menu.IsOpen = true; Pump();
                    menu.Items.OfType<MenuItem>().Single(i => i.Name == "DuplicateTabMenuItem").RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
                    menu.IsOpen = false; Pump();
                    CheckCopy((ExplorerTab)owner.SelectedItem, folder, locked ? "duplicate after locked region" : "duplicate inside group");
                    Assert(!locked || tabs.IndexOf(source) < tabs.IndexOf(other), mode + ": locked sources retain their relative order");
                }
            }
            finally
            {
                vm.UnlockTabCommand.Execute(source); vm.UnlockTabCommand.Execute(other);
                foreach (var definition in grouped.TabGroups!.Except(definitions).ToArray()) grouped.TryRemoveTabGroup(definition);
                Pump();
            }

            source.CurrentPath = string.Empty; source.ViewModel.NavigateToHome();
            owner.SetCurrentValue(TabControl.SelectedItemProperty, source); Pump();
            ClickButtonWithDiagnostics(Plus(), true); Pump();
            var home = (ExplorerTab)owner.SelectedItem;
            Assert(home.ViewModel.IsHomePage && string.IsNullOrEmpty(home.CurrentPath), mode + ": copying Home still opens Home");
            vm.CloseTabCommand.Execute(home); Pump();
        }
        finally
        {
            foreach (var added in tabs.Except(before).ToArray()) { added.IsLocked = false; vm.CloseTabCommand.Execute(added); }
            owner.SetCurrentValue(TabControl.SelectedItemProperty, original); Pump();
        }
    }
}
