using System.Collections.ObjectModel;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;
using FastExplorer.Views.Windows;

internal static partial class Program
{
    private static void CheckBackgroundImage(string root)
    {
        var service = FakeService(Path.Combine(root, "background.json"));
        var saved = service.GetSettings();
        saved.BackgroundImagePath = Path.Combine(root, "background.png");
        saved.BackgroundImageOpacity = 0;
        service.SaveSettings(saved);
        var model = new SettingsViewModel(service);
        Await(model.OnNavigatedToAsync());
        Assert(model.BackgroundImageOpacity == 0, "Initial settings navigation must preserve full transparency");
        Await(model.OnNavigatedFromAsync());
        using var persisted = System.Text.Json.JsonDocument.Parse(File.ReadAllText(Path.Combine(root, "background.json")));
        Assert(persisted.RootElement.GetProperty("BackgroundImageOpacity").GetDouble() == 0,
            "Leaving settings must persist zero opacity");

        // Simulate another window changing the whole background while this page is closed.
        saved.BackgroundImagePath = Path.Combine(root, "new-background.png");
        saved.BackgroundImageOpacity = 0.37;
        saved.BackgroundImageStretch = "HalfSize";
        saved.BackgroundImageVerticalAlignment = "End";
        service.SaveSettings(saved);
        Await(model.OnNavigatedToAsync());
        Assert(model.BackgroundImageOpacity == 0.37 && model.BackgroundImageStretch == BackgroundImageStretch.HalfSize
            && model.BackgroundImageVerticalAlignment == BackgroundImageAlignment.End,
            "Reopening settings must restore all values before any save can overwrite them");
        Assert(saved.BackgroundImageOpacity == 0.37 && saved.BackgroundImageStretch == "HalfSize",
            "Reading settings must preserve the shared background settings");
        saved.BackgroundImageOpacity = 0.0005;
        Await(model.OnNavigatedToAsync());
        Assert(model.BackgroundImageOpacity == 0.0005, "Small saved opacity values must be restored exactly");
        saved.BackgroundImageOpacity = 0;
        Await(model.OnNavigatedToAsync());
        Assert(model.BackgroundImageOpacity == 0, "Reopening settings must also preserve zero opacity");

        var bitmap = BitmapSource.Create(1, 1, 96, 96, PixelFormats.Bgra32, null, new byte[] { 0, 0, 255, 255 }, 4);
        var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using (var stream = File.Create(saved.BackgroundImagePath)) encoder.Save(stream);
        var vm = (MainWindowViewModel)RuntimeHelpers.GetUninitializedObject(typeof(MainWindowViewModel));
        SetField(vm, "_menuItems", new ObservableCollection<object>());
        SetField(vm, "_footerMenuItems", new ObservableCollection<object>());
        var window = new MainWindow(vm, null!, null!, new Wpf.Ui.SnackbarService(), service);
        SetField(window, "_cachedExplorerPageViewModel", new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service));
        var bottom = (ImageBrush)window.FindName("BackgroundImageBrush");
        var overlay = (ImageBrush)window.FindName("BackgroundImageOverlayBrush");
        Assert(bottom.Opacity == 0 && overlay.Opacity == 0, "Background layers must start hidden");
        Task Load() => (Task)typeof(MainWindow).GetMethod("LoadBackgroundImageAsync",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!.Invoke(window, null)!;
        var updateBackgroundSize = typeof(MainWindow).GetMethod("UpdateBackgroundImageSize",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!;
        void Resize(double width, double height) => updateBackgroundSize.Invoke(window, [new System.Windows.Size(width, height)]);

        var startupLoad = Load();
        Resize(1000, 600);
        Await(startupLoad);
        Assert(bottom.ImageSource != null && bottom.Opacity == 0 && overlay.Opacity == 0,
            "Startup decoding must apply full transparency to both layers");

        saved.BackgroundImageOpacity = 0.8;
        var pending = Load();
        window.ApplyBackgroundImage(saved.BackgroundImagePath, 0, BackgroundImageStretch.Fill,
            BackgroundImageAlignment.Center, BackgroundImageAlignment.Center);
        Await(pending);
        Assert(bottom.Opacity == 0 && overlay.Opacity == 0 && bottom.Stretch == Stretch.UniformToFill,
            "A pending startup load must not restore old opacity or layout after a newer change");
        pending = Load();
        window.ApplyBackgroundImage(null, 0, BackgroundImageStretch.Fill,
            BackgroundImageAlignment.Center, BackgroundImageAlignment.Center);
        Await(pending);
        Assert(bottom.ImageSource == null && overlay.ImageSource == null,
            "Clearing an image must invalidate a pending startup load");

        window.ApplyBackgroundImage(saved.BackgroundImagePath, 0.37, BackgroundImageStretch.HalfSize,
            BackgroundImageAlignment.End, BackgroundImageAlignment.Center);
        var loadedImage = bottom.ImageSource;
        Assert(loadedImage is BitmapImage { IsFrozen: true } && ReferenceEquals(overlay.ImageSource, loadedImage),
            "Both background layers must share the decoded bitmap");
        File.Delete(saved.BackgroundImagePath);
        Resize(1200, 800);
        Assert(ReferenceEquals(bottom.ImageSource, loadedImage) && ReferenceEquals(overlay.ImageSource, loadedImage),
            "Resizing must reuse the decoded bitmap even if the source file is unavailable");
        var viewport = new System.Windows.Rect(400, 400, 400, 400);
        Assert(bottom.Viewport == viewport && overlay.Viewport == viewport,
            "Half-size right/bottom alignment must move both layers to the same viewport");
        Assert(bottom.Opacity == 0.37 && overlay.Opacity == 0.37,
            "Resizing must preserve the most recently applied opacity");
        window.ApplyBackgroundImage(saved.BackgroundImagePath, 0.37, BackgroundImageStretch.HalfSize,
            BackgroundImageAlignment.End, BackgroundImageAlignment.Center);
        Assert(bottom.ImageSource == null && overlay.ImageSource == null,
            "Explicitly applying an unavailable file must still clear both layers");
    }
}
