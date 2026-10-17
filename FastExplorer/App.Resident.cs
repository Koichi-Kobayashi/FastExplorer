using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastExplorer.Views.Windows;
using System.Windows;

namespace FastExplorer;

public partial class App
{
    internal ResidentWindowService? Resident { get; private set; }

    private void InitializeResident()
    {
        if (MainWindow is not MainWindow window) return;
        var settings = (WindowSettingsService)Services.GetService(typeof(WindowSettingsService))!;
        var page = (ExplorerPageViewModel)Services.GetService(typeof(ExplorerPageViewModel))!;
        Resident = new ResidentWindowService(window, settings, page.SetWindowSuspended, path => NavigateResident(window, page, path));
    }

    private static async void NavigateResident(MainWindow window, ExplorerPageViewModel page, string path)
    {
        try
        {
            window.Navigate(typeof(ExplorerPage));
            await page.OpenResidentPathAsync(path);
        }
        catch { /* 一覧の通常のナビゲーションがエラーを通知する。常駐の受信処理は継続する。 */ }
    }

    internal void PrepareForExit() => Resident?.PrepareForExit();
    protected override void OnSessionEnding(SessionEndingCancelEventArgs e)
    {
        PrepareForExit();
        base.OnSessionEnding(e);
    }
}
