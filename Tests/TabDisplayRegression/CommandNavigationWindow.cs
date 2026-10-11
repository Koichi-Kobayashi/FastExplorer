using System.IO;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void RunCommandNavigationWindow(Application app, WindowSettingsService service, string root, bool split)
    {
        ConfigurePageResources(app);
        string parent = Path.Combine(root, "Parent");
        string child = Path.Combine(parent, "Child");
        Directory.CreateDirectory(child);
        File.WriteAllText(Path.Combine(child, "sample.txt"), "Navigation test");
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Navigation test", service);
        owner.Tabs.Add(tab); owner.SelectedTab = tab;
        if (split)
        {
            owner.ToggleSplitPaneCommand.Execute(null);
            owner.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        }
        owner.IsCommandBarVisible = true;
        var page = new ExplorerPage(owner);
        SetField(page, "_cachedWindowSettingsService", service);
        var bar = (CommandBar)page.Resources["TitleBarCommandBar"];
        bar.CommandExecuted += (_, e) => System.Console.WriteLine("COMMAND: " + e.Result.Success + " " + e.Result.ErrorMessage);
        page.AddHandler(UIElement.PreviewMouseLeftButtonDownEvent, new System.Windows.Input.MouseButtonEventHandler((_, e) => System.Console.WriteLine("DOWN: " + e.ClickCount + " " + e.OriginalSource.GetType().Name + " captured=" + System.Windows.Input.Mouse.Captured)), true);
        page.AddHandler(UIElement.PreviewMouseLeftButtonUpEvent, new System.Windows.Input.MouseButtonEventHandler((_, e) => page.Dispatcher.BeginInvoke(new System.Action(() => System.Console.WriteLine("UP captured=" + System.Windows.Input.Mouse.Captured)))), true);
        var layout = new Grid();
        layout.RowDefinitions.Add(new RowDefinition { Height = new GridLength(48) });
        layout.RowDefinitions.Add(new RowDefinition());
        layout.Children.Add(bar); Grid.SetRow(page, 1); layout.Children.Add(page);
        var window = new Window { Title = "Fast Explorer navigation test", Content = layout, Width = 1100, Height = 650, Left = 80, Top = 80 };
        window.Closed += (_, _) => app.Shutdown();
        window.Loaded += async (_, _) =>
        {
            await tab.ViewModel.NavigateToDirectoryAsync(parent);
            if (split && owner.SelectedRightPaneTab != null)
                await owner.SelectedRightPaneTab.ViewModel.NavigateToDirectoryAsync(parent);
            bar.FocusInput();
            ((TextBox)bar.FindName("CommandInput")).Text = (split ? "r cd \"" : "cd \"") + child + "\"";
            System.Console.WriteLine("READY: " + child);
        };
        app.Run(window);
    }
}
