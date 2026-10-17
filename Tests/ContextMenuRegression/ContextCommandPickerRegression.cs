using System.IO;
using System.Diagnostics;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;
using FastExplorer.Views.Windows;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;
using TextBlock = System.Windows.Controls.TextBlock;

internal static class ContextCommandPickerRegression
{
    private static void CheckPressedButton(Button button, Action<bool, string> assert)
    {
        using var trace = new StringWriter();
        using var listener = new TextWriterTraceListener(trace);
        PresentationTraceSources.Refresh();
        var source = PresentationTraceSources.DataBindingSource;
        var previousLevel = source.Switch.Level;
        source.Listeners.Add(listener);
        source.Switch.Level = SourceLevels.Warning;
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        var hoverKey = (DependencyPropertyKey)typeof(UIElement).GetField("IsMouseOverPropertyKey", flags)!.GetValue(null)!;
        var pressedKey = (DependencyPropertyKey)typeof(ButtonBase).GetField("IsPressedPropertyKey", flags)!.GetValue(null)!;
        var writeFlag = typeof(UIElement).GetMethod("WriteFlag", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var hoverFlag = Enum.Parse(writeFlag.GetParameters()[0].ParameterType, "IsMouseOverCache");
        try
        {
            var probe = new TextBlock { DataContext = new object() };
            probe.SetBinding(TextBlock.TextProperty, new Binding("MissingDiagnosticProbe"));
            Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
            listener.Flush();
            assert(trace.ToString().Contains("MissingDiagnosticProbe"), "Binding listener detects errors");
            BindingOperations.ClearBinding(probe, TextBlock.TextProperty);
            trace.GetStringBuilder().Clear();
            writeFlag.Invoke(button, new[] { hoverFlag, (object)true });
            button.SetValue(hoverKey, true);
            button.SetValue(pressedKey, true);
            Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
            assert(button.IsPressed && button.IsMouseOver, "Dialog button exercises the pressed template trigger");
            listener.Flush();
            assert(string.IsNullOrWhiteSpace(trace.ToString()), "Dialog button press has no binding errors: " + trace);
            assert(ReferenceEquals(button.Foreground, ((Wpf.Ui.Controls.Button)button).PressedForeground), "Pressed foreground comes from the button itself");
        }
        finally
        {
            button.SetValue(pressedKey, false);
            writeFlag.Invoke(button, new[] { hoverFlag, (object)false });
            button.SetValue(hoverKey, false);
            source.Listeners.Remove(listener);
            source.Switch.Level = previousLevel;
        }
    }

    private static void CheckFavoriteColors(ContextMenuSettingsPage page, SettingsViewModel settings, Action<bool, string> assert)
    {
        var app = Application.Current;
        const string selectionBrushKey = "SubtleFillColorSecondaryBrush";
        var hadSelectionBrush = app.Resources.Contains(selectionBrushKey);
        var originalSelectionBrush = app.Resources[selectionBrushKey];
        var originalFavorites = settings.ContextMenuFavorites.ToArray();
        var originalSelection = settings.SelectedContextMenuFavorite;
        var list = (ListBox)page.FindName("ContextMenuFavoritesListBox");
        try
        {
            settings.ContextMenuFavorites.Clear();
            settings.ContextMenuFavorites.Add("BuiltIn.CopyPath");
            settings.ContextMenuFavorites.Add("BuiltIn.Copy");
            list.SelectedIndex = 0;
            list.BringIntoView(); page.UpdateLayout(); list.UpdateLayout();
            try { Wait(() => list.ItemContainerGenerator.ContainerFromIndex(1) is ListBoxItem); }
            catch (InvalidOperationException ex)
            {
                throw new InvalidOperationException($"Favorite list did not render: settings={settings.ContextMenuFavorites.Count}, items={list.Items.Count}, loaded={page.IsLoaded}, visible={page.IsVisible}, list size={list.ActualWidth}x{list.ActualHeight}, attached={Window.GetWindow(page) != null}", ex);
            }
            var selected = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(0);
            var other = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(1);
            var border = (Border)selected.Template.FindName("FavoriteBorder", selected);
            var otherBorder = (Border)other.Template.FindName("FavoriteBorder", other);
            var indicator = (Border)selected.Template.FindName("SelectionIndicator", selected);
            var otherIndicator = (Border)other.Template.FindName("SelectionIndicator", other);
            assert(indicator.Visibility == Visibility.Visible && otherIndicator.Visibility == Visibility.Collapsed,
                "Only the selected favorite has a visible marker");
            assert(ReferenceEquals(indicator.Background, app.FindResource("TextFillColorPrimaryBrush")),
                "Selection marker uses the contrasting theme text color");
            assert(!ReferenceEquals(border.Background, app.FindResource("AccentFillColorDefaultBrush")),
                "Favorite selection does not reuse the accent that can match the window background");
            foreach (var color in new[] { Colors.Plum, Colors.DarkSlateBlue })
            {
                var brush = new SolidColorBrush(color);
                app.Resources[selectionBrushKey] = brush;
                Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
                assert(ReferenceEquals(border.Background, brush), $"Favorite selection follows live theme color changes: actual={border.Background}, expected={brush}, selected={selected.IsSelected}, selectedIndex={list.SelectedIndex}, items={list.Items.Count}, sameContainer={ReferenceEquals(list.ItemContainerGenerator.ContainerFromIndex(0), selected)}, lookup={ReferenceEquals(border.FindResource(selectionBrushKey), brush)}, loaded={page.IsLoaded}");
                assert(!ReferenceEquals(otherBorder.Background, brush), "Theme selection does not color unselected favorites");
                assert(ReferenceEquals(selected.Foreground, app.FindResource("TextFillColorPrimaryBrush")), "Favorite text follows the theme text color");
                list.Focus(); Keyboard.ClearFocus();
                assert(ReferenceEquals(border.Background, brush), "Favorite selection keeps theme color without keyboard focus");
                assert(indicator.Visibility == Visibility.Visible, "Selection marker remains visible without keyboard focus");
            }
        }
        finally
        {
            if (hadSelectionBrush) app.Resources[selectionBrushKey] = originalSelectionBrush;
            else app.Resources.Remove(selectionBrushKey);
            settings.ContextMenuFavorites.Clear();
            foreach (var favorite in originalFavorites) settings.ContextMenuFavorites.Add(favorite);
            settings.SelectedContextMenuFavorite = originalSelection;
        }
    }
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
        var settingsWindow = new SettingsWindow(settings) { Owner = owner, ShowInTaskbar = false };
        settingsWindow.Show();
        var frame = (Frame)settingsWindow.FindName("SettingsContentFrame");
        ((ButtonBase)settingsWindow.FindName("ContextMenuNavItem")).RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
        Wait(() => frame.Content is ContextMenuSettingsPage { IsLoaded: true });
        var page = (ContextMenuSettingsPage)frame.Content;
        var host = settingsWindow.FindName("RootContentDialog") as ContentDialogHost;
        assert(host != null, "Actual SettingsWindow must provide its own dialog host");
        var grid = (Grid)settingsWindow.FindName("RootGrid");
        try
        {
            foreach (var theme in new[] { "Light", "Dark" })
            {
                var app = Application.Current;
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                CheckFavoriteColors(page, settings, assert);
                var button = (Button)page.FindName("AddContextMenuFavoriteButton");
                button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent, button));
                Wait(() => host!.Content is ContentDialog);
                var dialog = (ContentDialog)host!.Content;
                var picker = (ContextCommandPickerViewModel)((ContextCommandPicker)dialog.Content).DataContext;
                assert(picker.Candidates.Count == 19 && picker.Candidates.All(candidate => candidate.Id.StartsWith("BuiltIn.")), "Picker must list only stable built-in candidates");
                assert(!dialog.IsPrimaryButtonEnabled, "Add must be disabled with no new selection");
                picker.Candidates.Single(candidate => candidate.Id == "BuiltIn.CopyPath").IsSelected = true;
                Wait(() => dialog.IsPrimaryButtonEnabled);
                assert(!button.IsEnabled, "Repeated picker opens must be blocked");
                settingsWindow.UpdateLayout();
                assert(dialog.ActualWidth > 0 && dialog.ActualHeight > 0, "ContentDialog must render in " + theme);
                CheckPressedButton((Button)dialog.Template.FindName("PrimaryButton", dialog), assert);
                CheckPressedButton((Button)dialog.Template.FindName("CloseButton", dialog), assert);
                var bitmap = new RenderTargetBitmap((int)settingsWindow.ActualWidth, (int)settingsWindow.ActualHeight, 96, 96, PixelFormats.Pbgra32);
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
            if (host?.Content is ContentDialog dialog) dialog.Hide();
            settingsWindow.Close();
        }
    }
}
