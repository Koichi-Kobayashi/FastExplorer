using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;

internal static class ContextCommandPickerRegression
{
    private static void Wait(Func<bool> ready)
    {
        var stop = DateTime.UtcNow.AddSeconds(10);
        while (!ready() && DateTime.UtcNow < stop)
        {
            Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
            Thread.Sleep(5);
        }
        if (!ready()) throw new InvalidOperationException("Picker UI did not settle");
    }

    internal static void Run(SettingsViewModel settings, WindowSettingsService service, Window owner, Action<bool, string> assert)
    {
        var originalContent = owner.Content;
        var originalWidth = owner.Width;
        var originalHeight = owner.Height;
        var host = new ContentDialogHost();
        var page = new GeneralSettingsPage(settings);
        var grid = new Grid();
        grid.Children.Add(page); grid.Children.Add(host);
        NameScope.SetNameScope(owner, new NameScope());
        owner.RegisterName("RootContentDialog", host);
        owner.Width = 640; owner.Height = 640; owner.Content = grid;
        try
        {
            foreach (var theme in new[] { "Light", "Dark" })
            {
                var app = Application.Current;
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                var button = (Button)page.FindName("AddContextMenuFavoriteButton");
                button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent, button));
                Wait(() => host.Content is ContentDialog);
                var dialog = (ContentDialog)host.Content;
                var picker = (ContextCommandPickerViewModel)((ContextCommandPicker)dialog.Content).DataContext;
                assert(picker.Candidates.Count == 19 && picker.Candidates.All(candidate => candidate.Id.StartsWith("BuiltIn.")), "Picker must list only stable built-in candidates");
                assert(!dialog.IsPrimaryButtonEnabled, "Add must be disabled with no new selection");
                picker.Candidates.Single(candidate => candidate.Id == "BuiltIn.CopyPath").IsSelected = true;
                Wait(() => dialog.IsPrimaryButtonEnabled);
                assert(!button.IsEnabled, "Repeated picker opens must be blocked");
                owner.UpdateLayout();
                assert(dialog.ActualWidth > 0 && dialog.ActualHeight > 0, "ContentDialog must render in " + theme);
                var bitmap = new RenderTargetBitmap((int)owner.ActualWidth, (int)owner.ActualHeight, 96, 96, PixelFormats.Pbgra32);
                bitmap.Render(grid);
                var previewDir = Environment.GetEnvironmentVariable("FASTEXPLORER_PICKER_PREVIEW_DIR");
                if (!string.IsNullOrEmpty(previewDir))
                {
                    Directory.CreateDirectory(previewDir);
                    var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
                    using var file = File.Create(Path.Combine(previewDir, "favorite-picker-" + theme + ".png"));
                    encoder.Save(file);
                }
                dialog.Hide(theme == "Light" ? ContentDialogResult.None : ContentDialogResult.Primary);
                Wait(() => host.Content == null && button.IsEnabled);
                if (theme == "Light") assert(service.GetSettings().ContextMenuFavorites.Count == 0, "Cancel must not save selected candidates");
                else assert(service.GetSettings().ContextMenuFavorites.SequenceEqual(new[] { "BuiltIn.CopyPath" }), "Dialog confirmation must persist selection");
            }
            var registeredPicker = settings.CreateContextCommandPicker();
            var registered = registeredPicker.Candidates.Single(candidate => candidate.Id == "BuiltIn.CopyPath");
            assert(registered.IsRegistered && registered.IsSelected && !registered.CanSelect, "Existing favorite must be checked and disabled");
            assert(!registeredPicker.CanAdd, "Registered checks alone must not enable Add");
        }
        finally
        {
            if (host.Content is ContentDialog dialog) dialog.Hide();
            owner.Content = originalContent; owner.Width = originalWidth; owner.Height = originalHeight;
            owner.UnregisterName("RootContentDialog");
        }
    }
}
