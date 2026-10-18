using System.Collections;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static class RightClickSelectionRegression
{
    internal static void Run(Window owner, ExplorerViewModel model, WindowSettingsService settings,
        Action<bool, string> assert, Func<string> clipboard)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var app = Application.Current;
        app.Resources.MergedDictionaries.Add(new ResourceDictionary
            { Source = new Uri("pack://application:,,,/FastExplorer;component/Controls/FileDataGridTemplate.xaml") });
        var source = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/App.xaml")));
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        foreach (var element in source.Descendants().Where(element => element.Name.NamespaceName == "clr-namespace:FastExplorer.Helpers.Converter"))
            app.Resources[(string)element.Attribute(x + "Key")!] = Activator.CreateInstance(typeof(ExplorerTab).Assembly.GetType("FastExplorer.Helpers.Converter." + element.Name.LocalName)!)!;
        var pageModel = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: settings);
        var tab = new ExplorerTab { ViewModel = model, IsItemsLoaded = true, CurrentPath = model.CurrentPath };
        pageModel.Tabs.Add(tab); pageModel.SelectedTab = tab;
        var page = new ExplorerPage(pageModel);
        // 実ユーザーの初期フォルダー読み込みは行わず、同じページの右クリック処理を使う。
        page.Loaded -= (RoutedEventHandler)typeof(ExplorerPage).GetMethod("ExplorerPage_Loaded", hidden)!
            .CreateDelegate(typeof(RoutedEventHandler), page);
        var original = owner.Content;
        var file = model.Items.First(item => !item.IsDirectory);
        var other = model.Items.Last(item => !item.IsDirectory);
        var folder = model.Items.First(item => item.IsDirectory);
        try
        {
            foreach (bool details in new[] { false, true })
            {
                ItemsControl control;
                IList selected;
                if (details)
                {
                    var grid = new DataGrid { AutoGenerateColumns = false, SelectionMode = DataGridSelectionMode.Extended,
                        SelectionUnit = DataGridSelectionUnit.FullRow, CanUserAddRows = false };
                    grid.Columns.Add(new DataGridTextColumn { Header = "名前", Binding = new Binding("Name"), Width = 300 });
                    control = grid; selected = grid.SelectedItems;
                }
                else
                {
                    var list = new ListView { SelectionMode = SelectionMode.Extended, DisplayMemberPath = "Name" };
                    control = list; selected = list.SelectedItems;
                }
                control.DataContext = tab; control.ItemsSource = model.Items;
                control.SetBinding(System.Windows.Controls.Primitives.Selector.SelectedItemProperty,
                    new Binding("ViewModel.SelectedItem") { Mode = BindingMode.TwoWay });
                control.AddHandler(System.Windows.Controls.Primitives.Selector.SelectionChangedEvent,
                    typeof(ExplorerPage).GetMethod("ListView_SelectionChanged", hidden)!
                        .CreateDelegate(typeof(SelectionChangedEventHandler), page));
                page.Content = control; owner.Content = page;
                owner.UpdateLayout();
                void RightClick(FileSystemItem item, FileSystemItem[] expected)
                {
                    var container = (FrameworkElement)control.ItemContainerGenerator.ContainerFromItem(item);
                    var args = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right)
                        { RoutedEvent = Mouse.PreviewMouseDownEvent, Source = container };
                    if (details)
                        typeof(ExplorerPage).GetMethod("TryShowDataGridRowContextMenu", hidden)!
                            .Invoke(page, [item.FullPath, args, container, control, tab]);
                    else
                        typeof(ExplorerPage).GetMethod("TryHandleListViewItemRightClick", hidden)!.Invoke(page, [container, args]);
                    assert(selected.Cast<FileSystemItem>().SequenceEqual(expected), "右クリックした項目の選択表示がメニュー対象と一致する");
                    assert(model.SelectedItems.SequenceEqual(expected), "メニュー表示前に選択をViewModelへ同期する");
                    var menu = (ContextMenu)typeof(FilesContextMenuWrapper).GetField("_currentContextMenu", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
                    var copy = menu.Items.OfType<MenuItem>().Single(entry => entry.Uid == "BuiltIn.CopyPath");
                    copy.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, copy));
                    if (copy.Command?.CanExecute(copy.CommandParameter) == true) copy.Command.Execute(copy.CommandParameter);
                    assert(clipboard() == string.Join(Environment.NewLine, expected.Select(entry => entry.FullPath)), "パスのコピーが右クリック後の選択だけを対象にする");
                    menu.IsOpen = false;
                    Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
                }
                selected.Clear(); model.SelectedItems.Clear(); model.SelectedItem = null;
                RightClick(file, [file]);
                selected.Clear(); selected.Add(file); selected.Add(other);
                RightClick(folder, [folder]);
                RightClick(other, [other]);
                selected.Clear(); selected.Add(file); selected.Add(folder);
                RightClick(folder, [file, folder]);
            }
        }
        finally { owner.Content = original; }
    }
}
