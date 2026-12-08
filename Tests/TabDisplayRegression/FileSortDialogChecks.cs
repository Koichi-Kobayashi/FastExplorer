using System.Collections.ObjectModel;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Windows;

internal static partial class Program
{
    private static void CheckFileSortDialog(Application app, string root, string theme)
    {
        FastExplorer.App.ApplyThemeColorFromSettings(new FastExplorer.Services.WindowSettings());
        var keys = new[] { "ApplicationBackgroundBrush", "FileDetailsBackgroundBrush", "TabAndNavigationBackgroundBrush",
            "FileDetailsHeaderBackgroundBrush", "TextFillColorPrimaryBrush", "ControlFillColorDefaultBrush",
            "ControlFillColorSecondaryBrush", "ControlStrokeColorDefaultBrush", "AccentFillColorDefaultBrush" };
        var originals = keys.ToDictionary(key => key, key => app.FindResource(key));
        var owner = new Window { Style = new Style(typeof(Window)), Width = 800, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
        var sourceFile = Path.Combine(root, "sort-do-not-move-" + theme + ".txt");
        File.WriteAllText(sourceFile, "unchanged");
        try
        {
            owner.Show();
            foreach (var targetName in new[] { "FolderList", "MoveButton", "CancelButton", "accept", "cancel" })
            {
                // Avoid loading real favourites or creating a Today folder on the user's desktop.
                var model = (FileSortDialogViewModel)RuntimeHelpers.GetUninitializedObject(typeof(FileSortDialogViewModel));
                model.SourceFilePath = sourceFile;
                model.SortFolders = new ObservableCollection<SortFolderItem>
                {
                    new() { Name = "仕分け先", Path = root },
                    new() { Name = "別のフォルダー", Path = Path.Combine(root, "Other") }
                };
                if (targetName == "FolderList")
                    for (int i = 0; i < 12; i++)
                        model.SortFolders.Add(new SortFolderItem { Name = $"仕分け先 {i + 1}", Path = Path.Combine(root, $"Folder {i + 1}") });
                var dialog = new FileSortDialog(model) { Owner = owner };
                Exception? failure = null;
                var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
                timer.Tick += (_, _) =>
                {
                    timer.Stop();
                    try
                    {
                        Assert(dialog.Owner == owner && dialog.WindowStartupLocation == WindowStartupLocation.CenterOwner,
                            "File sort dialog belongs to the originating window");
                        var list = (ListBox)dialog.FindName("FolderList");
                        Assert(list.SelectedIndex == 0 && model.SelectedFolder == model.SortFolders[0], "First sort candidate is selected");
                        var background = new SolidColorBrush(theme == "Dark" ? Color.FromRgb(38, 46, 62) : Color.FromRgb(232, 242, 250));
                        var foreground = new SolidColorBrush(theme == "Dark" ? Colors.WhiteSmoke : Colors.DarkSlateGray);
                        var control = new SolidColorBrush(theme == "Dark" ? Color.FromRgb(48, 57, 75) : Colors.AliceBlue);
                        var selected = new SolidColorBrush(theme == "Dark" ? Colors.DarkSlateBlue : Colors.Plum);
                        app.Resources["ApplicationBackgroundBrush"] = background;
                        var contentBackground = new SolidColorBrush(theme == "Dark" ? Colors.DarkSlateGray : Colors.WhiteSmoke);
                        var captionBackground = new SolidColorBrush(theme == "Dark" ? Colors.DarkSlateBlue : Colors.LightSteelBlue);
                        var footerBackground = new SolidColorBrush(theme == "Dark" ? Colors.DarkCyan : Colors.LightCyan);
                        app.Resources["FileDetailsBackgroundBrush"] = contentBackground;
                        app.Resources["TabAndNavigationBackgroundBrush"] = captionBackground;
                        app.Resources["FileDetailsHeaderBackgroundBrush"] = footerBackground;
                        app.Resources["TextFillColorPrimaryBrush"] = foreground;
                        app.Resources["ControlFillColorDefaultBrush"] = control;
                        app.Resources["AccentFillColorDefaultBrush"] = selected;
                        Pump(); dialog.UpdateLayout();
                        Assert(ReferenceEquals(dialog.Background, background) && ReferenceEquals(((Grid)dialog.Content).Background, contentBackground),
                            $"{theme}: sort dialog follows the custom window and content brushes");
                        var titleBar = Descendants<Wpf.Ui.Controls.TitleBar>(dialog).Single();
                        Assert(ReferenceEquals(titleBar.Background, captionBackground), "Fluent caption follows the shared palette");
                        Assert(Descendants<Border>(dialog).Any(b => ReferenceEquals(b.Style, app.FindResource("DialogFooterStyle")) &&
                            ReferenceEquals(b.Background, footerBackground)), "Fluent footer follows the shared palette");
                        Assert(ReferenceEquals(dialog.Foreground, foreground) && ReferenceEquals(list.Background, control), "Text and candidate background follow the custom theme");
                        var item = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(0);
                        Assert(ReferenceEquals(item.Background, selected) && ReferenceEquals(item.Foreground, foreground), "Selected candidate follows theme colours");
                        var viewer = Descendants<ScrollViewer>(list).Single();
                        var verticalBar = (ScrollBar)viewer.Template.FindName("PART_VerticalScrollBar", viewer);
                        var viewport = (ScrollContentPresenter)viewer.Template.FindName("PART_ScrollContentPresenter", viewer);
                        if (targetName == "FolderList")
                        {
                            Assert(verticalBar.IsVisible && viewer.ScrollableHeight > 0, "A long folder list needs a vertical scroll bar");
                            var itemBorder = (Border)item.Template.FindName("ItemBorder", item);
                            double rowRight = itemBorder.TranslatePoint(new Point(itemBorder.ActualWidth, 0), viewer).X;
                            double scrollBarLeft = verticalBar.TranslatePoint(new Point(0, 0), viewer).X;
                            Assert(rowRight <= scrollBarLeft, "The selected folder row ends before the scroll bar");
                            list.ScrollIntoView(list.Items[list.Items.Count - 1]);
                            Pump();
                            Assert(viewer.VerticalOffset > 0 && list.ItemContainerGenerator.ContainerFromIndex(list.Items.Count - 1) is ListBoxItem,
                                "The list can scroll to the last destination");
                            list.ScrollIntoView(list.Items[0]);
                            Pump();
                            item = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(0);
                        }
                        else
                        {
                            Assert(!verticalBar.IsVisible && Math.Abs(viewport.ActualWidth - viewer.ActualWidth) < 1,
                                "A short list uses the full viewport width");
                        }
                        var move = (Button)dialog.FindName("MoveButton");
                        Assert(ReferenceEquals(move.Background, control) && ReferenceEquals(move.Foreground, foreground), "Action buttons follow theme colours");
                        if (targetName == "FolderList")
                        {
                            var content = (FrameworkElement)dialog.Content;
                            var image = new RenderTargetBitmap((int)Math.Ceiling(content.ActualWidth), (int)Math.Ceiling(content.ActualHeight), 96, 96, PixelFormats.Pbgra32);
                            image.Render(content);
                            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(image));
                            using var output = File.Create(Path.Combine(Directory.GetCurrentDirectory(), ".test-results", "file-sort-dialog-" + theme + ".png"));
                            encoder.Save(output);
                        }
                        if (targetName is "accept" or "cancel")
                        {
                            var button = (Button)dialog.FindName(targetName == "accept" ? "MoveButton" : "CancelButton");
                            Invoke(button, "OnClick");
                        }
                        else
                        {
                            var target = targetName == "FolderList" ? (UIElement)item : (UIElement)dialog.FindName(targetName);
                            Keyboard.Focus(target);
                            var escape = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(dialog)!, 0, Key.Escape)
                                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                            target.RaiseEvent(escape);
                            Assert(escape.Handled && !dialog.IsVisible, "Escape cancels from " + targetName);
                        }
                    }
                    catch (Exception ex) { failure = ex; }
                    finally { if (dialog.IsVisible) dialog.Close(); }
                };
                timer.Start();
                var result = dialog.ShowDialog();
                if (failure != null) throw failure;
                Assert(result == (targetName == "accept"), "Sort dialog preserves accept/cancel result");
                Assert(File.ReadAllText(sourceFile) == "unchanged", "Dialog presentation does not move a file on cancellation");
            }
            var properties = PropertiesDialog.CreateAsync(sourceFile);
            Await(properties);
            var propertyWindow = properties.Result;
            try
            {
                Assert(ReferenceEquals(propertyWindow.Background, app.FindResource("ApplicationBackgroundBrush")), "Properties dialog uses application background at runtime");
                Assert(ReferenceEquals(((Grid)propertyWindow.Content).Background, app.FindResource("FileDetailsBackgroundBrush")), "Properties content matches settings");
            }
            finally { propertyWindow.Close(); }
        }
        finally
        {
            owner.Close();
            foreach (var resource in originals) app.Resources[resource.Key] = resource.Value;
        }
    }
}
