using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Windows;

internal static class TagManagementFlow
{
    internal static void Show(Window owner)
    {
        var existing = Application.Current.Windows.OfType<SettingsWindow>().FirstOrDefault();
        if (existing != null)
        {
            existing.ShowTagsPage();
            existing.WindowState = WindowState.Normal;
            existing.Activate();
            return;
        }
        if (App.Services.GetService(typeof(SettingsViewModel)) is not SettingsViewModel settings) return;
        var window = new SettingsWindow(settings, openTags: true) { Owner = owner };
        window.ShowDialog();
    }
}
