using System.IO;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using Dialog = Wpf.Ui.Controls.MessageBox;
using DialogButton = Wpf.Ui.Controls.MessageBoxButton;

internal static partial class Program
{
    private static void CheckPermanentDeleteDialogs(Application app, WindowSettingsService service, string root, string[] args)
    {
        var originalLanguage = LocalizationHelper.CurrentLanguageCode;
        try
        {
            foreach (var language in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "hi-IN", "ko-KR", "zh-Hans" })
            {
                LocalizationHelper.SetLanguageCodeForStartup(language);
                foreach (var selection in new DeleteTarget.Selection[][]
                {
                    [new("", "日本語.txt", false)], [new("", "資料", true)], [new("", "資料", true), new("", "日本語.txt", false)]
                })
                {
                    var box = new PermanentDeleteConfirmation(selection);
                    Assert(!box.Title.StartsWith("ShiftDelete") && box.Content is string content &&
                        content.Contains(selection.Length == 1 ? selection[0].Name : "2") &&
                        content.Split("\n\n").Length == 2 && !content.Contains("ShiftDelete"),
                        $"Localized title, selection, and warning in {language}.");
                }
            }
            LocalizationHelper.SetLanguageCodeForStartup("ja-JP");
            foreach (var theme in new[] { "Light", "Dark" })
            {
                ConfigureLayoutTheme(app, theme);
                if (theme == "Dark") FastExplorer.App.ResetToDefaultDarkThemeColors();
                else
                {
                    FastExplorer.App.ApplyThemeColorFromSettings(new WindowSettings
                        { ThemeColorCode = "#CAE2F4", ThemeSecondaryColorCode = "#EFF6FC" });
                    app.Resources["TextFillColorPrimaryBrush"] = Brushes.Black;
                }
                ConfigurePageResources(app);
                CheckTheme(theme);
            }
        }
        finally { LocalizationHelper.SetLanguageCodeForStartup(originalLanguage); }

        void CheckTheme(string theme)
        {
            var folder = Directory.CreateDirectory(Path.Combine(root, theme)).FullName;
            var selectedPath = Path.Combine(folder, "資料.txt");
            var retainedPath = Path.Combine(folder, "変更後の選択.txt");
            File.WriteAllText(selectedPath, "fixture");
            File.WriteAllText(retainedPath, "keep");
            var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
            var tab = Tab("permanent-delete", service);
            owner.Tabs.Add(tab);
            owner.SelectedTab = tab;
            ExplorerTab? other = null;
            if (theme == "Dark")
            {
                owner.ToggleSplitPaneCommand.Execute(null);
                other = owner.SelectedLeftPaneTab!;
                tab = owner.SelectedRightPaneTab!;
            }
            var model = tab.ViewModel;
            model.ViewMode = ViewMode.Details;
            var page = new ExplorerPage(owner);
            SetField(page, "_cachedWindowSettingsService", service);
            var oldMain = app.MainWindow;
            var window = new Window { Content = page, Width = 900, Height = 560, ShowInTaskbar = false };
            try
            {
                app.MainWindow = window;
                window.Show();
                Await(model.NavigateToDirectoryAsync(folder));
                string? otherPath = null;
                if (other != null)
                {
                    other.ViewModel.ViewMode = ViewMode.Details;
                    var otherFolder = Directory.CreateDirectory(Path.Combine(root, "other-pane")).FullName;
                    otherPath = Path.Combine(otherFolder, "資料.txt");
                    File.WriteAllText(otherPath, "retain in left pane");
                    Await(other.ViewModel.NavigateToDirectoryAsync(otherFolder));
                }
                Pump();
                var grid = Descendants<DataGrid>(page).Single(list => list.IsVisible && list.DataContext == tab);
                if (other != null)
                {
                    var leftGrid = Descendants<DataGrid>(page).Single(list => list.IsVisible && list.DataContext == other);
                    leftGrid.SelectedItem = other.ViewModel.Items.Single();
                }
                var selected = model.Items.Single(item => item.FullPath == selectedPath);
                var retained = model.Items.Single(item => item.FullPath == retainedPath);
                grid.SelectedItem = selected;
                Keyboard.Focus(grid);
                Pump();
                grid.SelectedItems.Clear();
                var beforeEmpty = model.DeleteItemsCommand.ExecutionTask;
                Assert(SendShiftDelete(window) && model.DeleteItemsCommand.ExecutionTask == beforeEmpty,
                    "Shift+Delete on an empty selection has no effect.");
                grid.SelectedItem = selected;

                var search = Descendants<TextBox>(page).First(box => box.IsVisible &&
                    box.Name is "SearchTextBox" or "SearchTextBoxNormal");
                Keyboard.Focus(search);
                Assert(search.IsKeyboardFocused && !SendShiftDelete(window) &&
                    model.DeleteItemsCommand.ExecutionTask == beforeEmpty && File.Exists(selectedPath),
                    "Shift+Delete stays in the search text box.");

                FileListDirectionalNavigation.FocusItem(grid, selected);
                var renameKey = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.F2)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                ((UIElement)Keyboard.FocusedElement).RaiseEvent(renameKey);
                Pump();
                var edit = (TextBox)GetField(page, "_renameTextBox")!;
                Assert(edit.IsKeyboardFocused && !SendShiftDelete(window) &&
                    model.DeleteItemsCommand.ExecutionTask == beforeEmpty && File.Exists(selectedPath),
                    "Shift+Delete stays in the inline name editor.");
                var cancelRename = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Escape)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                edit.RaiseEvent(cancelRename);
                Pump();
                Keyboard.Focus(grid);

                Answer(box =>
                {
                    var button = CheckButtons(box);
                    int output = Array.IndexOf(args, "--screenshot-dir");
                    if (output >= 0) SaveDialogImage(box, args[output + 1], theme);
                    // Invoke the actual default button once its selection/focus have been verified.
                    ((IInvokeProvider)new ButtonAutomationPeer(button).GetPattern(PatternInterface.Invoke)).Invoke();
                });
                Assert(File.Exists(selectedPath) && grid.IsKeyboardFocusWithin, "No preserves the file and list focus.");

                Answer(box =>
                {
                    var escape = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(box)!, 0, Key.Escape)
                        { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                    ((UIElement)Keyboard.FocusedElement).RaiseEvent(escape);
                    Assert(escape.Handled, "Escape cancels the confirmation.");
                });
                Assert(File.Exists(selectedPath), "Escape preserves the file.");

                Answer(box => ((Window)box).Close());
                Assert(File.Exists(selectedPath), "Closing the dialog preserves the file.");

                Answer(box =>
                {
                    grid.SelectedItem = retained;
                    box.TemplateButtonCommand.Execute(DialogButton.Primary);
                });
                SettleColumns(() => model.Items.All(item => item.FullPath != selectedPath),
                    "Confirmed deletion is reflected in the existing list.");
                Assert(!File.Exists(selectedPath) && File.Exists(retainedPath) && grid.SelectedItem == retained &&
                    grid.IsKeyboardFocusWithin, "Deletion uses the confirmed item and preserves the new selection and focus.");
                if (otherPath != null)
                    Assert(owner.ActivePane == 2 && File.Exists(otherPath) && other!.ViewModel.SelectedItem?.FullPath == otherPath,
                        "Shift+Delete in the right pane preserves the left pane selection and file.");
                using (var locked = new FileStream(retainedPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    Answer(box => box.TemplateButtonCommand.Execute(DialogButton.Primary), retained.Name, expectFailure: true);
                    Assert(File.Exists(retainedPath) && grid.IsKeyboardFocusWithin, "A failed deletion preserves the file and focus.");
                }
                if (theme == "Light" && args.Contains("--bulk-ui"))
                    CheckBulkDeletion(grid, model, window);

                void Answer(Action<Dialog> answer, string name = "資料.txt", bool expectFailure = false)
                {
                    Exception? error = null;
                    int confirmations = 0;
                    bool showedFailure = false;
                    var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(25) };
                    timer.Tick += (_, _) =>
                    {
                        var box = app.Windows.OfType<Dialog>().SingleOrDefault(dialog => dialog.IsVisible && dialog.IsLoaded);
                        if (box is null) return;
                        try
                        {
                            if (box is PermanentDeleteConfirmation)
                            {
                                Assert(++confirmations == 1 && box.Owner == window && box.Title == "ファイルの完全削除" &&
                                    Equals(box.Content, $"「{name}」を完全に削除しますか？\n\nこの操作は元に戻すことができません。"),
                                    "The owned confirmation shows the exact Japanese file text once.");
                                if (!expectFailure) timer.Stop();
                                answer(box);
                            }
                            else
                            {
                                Assert(expectFailure && confirmations == 1 && !showedFailure && box.Owner == window &&
                                    Equals(box.Content, LocalizationHelper.GetString("DeleteFailed", new object[] { name })),
                                    "A separate error message identifies the failed item.");
                                showedFailure = true;
                                timer.Stop();
                                box.TemplateButtonCommand.Execute(DialogButton.Close);
                            }
                        }
                        catch (Exception ex) { error = ex; timer.Stop(); ((Window)box).Close(); }
                    };
                    timer.Start();
                    try
                    {
                        Assert(SendShiftDelete(window), "The focused file list handles Shift+Delete.");
                        var pending = model.DeleteItemsCommand.ExecutionTask!;
                        Assert(SendShiftDelete(window) && model.DeleteItemsCommand.ExecutionTask == pending,
                            "A second key press while capturing the selection does not start a second confirmation.");
                        Await(pending.WaitAsync(TimeSpan.FromSeconds(12)));
                    }
                    finally { timer.Stop(); }
                    if (error != null) throw error;
                    Assert(confirmations == 1 && showedFailure == expectFailure, "Permanent deletion shows the expected dialogs.");
                }
            }
            finally
            {
                window.Close();
                app.MainWindow = oldMain;
                model.CleanupTabResources();
                other?.ViewModel.CleanupTabResources();
            }
        }

        void CheckBulkDeletion(DataGrid grid, ExplorerViewModel model, Window window)
        {
            const int count = 10001;
            var bulk = Directory.CreateDirectory(Path.Combine(root, "bulk-ui")).FullName;
            for (int i = 0; i < count; i++) File.WriteAllText(Path.Combine(bulk, $"{i:D5}.txt"), "fixture");
            Await(model.NavigateToDirectoryAsync(bulk));
            Pump();
            Keyboard.Focus(grid);
            grid.SelectAll();
            Assert(grid.SelectedItems.Count == count, "The GUI benchmark has selected every fixture.");
            var stopwatch = Stopwatch.StartNew();
            double confirmed = 0, finished = 0, maxAfterConfirmation = 0;
            var interval = TimeSpan.FromMilliseconds(10);
            var last = stopwatch.Elapsed.TotalMilliseconds;
            var tick = new DispatcherTimer(DispatcherPriority.Input) { Interval = interval };
            tick.Tick += (_, _) =>
            {
                var now = stopwatch.Elapsed.TotalMilliseconds;
                if (confirmed != 0) maxAfterConfirmation = Math.Max(maxAfterConfirmation, now - last);
                last = now;
                if (confirmed == 0 && app.Windows.OfType<PermanentDeleteConfirmation>().FirstOrDefault(box => box.IsVisible) is { } box)
                {
                    confirmed = now;
                    box.TemplateButtonCommand.Execute(DialogButton.Primary);
                }
            };
            tick.Start();
            try
            {
                Assert(SendShiftDelete(window), "The bulk benchmark uses the file list shortcut.");
                Await(model.DeleteItemsCommand.ExecutionTask!.WaitAsync(TimeSpan.FromSeconds(90)));
                finished = stopwatch.Elapsed.TotalMilliseconds;
                var deadline = stopwatch.Elapsed + TimeSpan.FromSeconds(60);
                while (grid.Items.Count != 0 && stopwatch.Elapsed < deadline) Await(Task.Delay(40));
            }
            finally { tick.Stop(); }
            Console.WriteLine($"ui-files={count} confirmMs={confirmed:F0} deleteMs={finished - confirmed:F0} " +
                $"viewMs={stopwatch.Elapsed.TotalMilliseconds - finished:F0} maxDispatcherIntervalMs={maxAfterConfirmation:F0}");
            var remaining = Directory.EnumerateFileSystemEntries(bulk).Count();
            Assert(confirmed > 0 && grid.Items.Count == 0 && remaining == 0,
                $"Bulk deletion removes all selected files and reconciles the GUI. Disk={remaining}, " +
                $"grid={grid.Items.Count}, model={model.Items.Count}, selected={grid.SelectedItems.Count}, " +
                $"editing={model.HasPendingSessionEdits}, deferrals={GetField(model, "_itemsViewRefreshDeferrals")}, " +
                $"pendingPaths={((HashSet<string>)GetField(model, "_operationChanges")!).Count}, " +
                $"applying={GetField(model, "_applyingOperationChanges")}, bulk={GetField(model, "_isBulkUpdatingItems")}, " +
                $"refreshPending={GetField(model, "_refreshPending")}, gate={UiInteractionGate.IsActive}.");
        }
    }

    private static bool SendShiftDelete(Window window)
    {
        const int vkShift = 0x10, vkLeftShift = 0xA0;
        var state = new byte[256];
        if (!GetKeyboardState(state)) throw new InvalidOperationException("Cannot read the test thread's keyboard state.");
        var original = (state[vkShift], state[vkLeftShift]);
        state[vkShift] |= 0x80;
        state[vkLeftShift] |= 0x80;
        if (!SetKeyboardState(state)) throw new InvalidOperationException("Cannot set the test thread's Shift state.");
        try
        {
            Assert(Keyboard.Modifiers == ModifierKeys.Shift, "The synthetic event carries only Shift.");
            var key = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Delete)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            ((UIElement)Keyboard.FocusedElement).RaiseEvent(key);
            return key.Handled;
        }
        finally
        {
            (state[vkShift], state[vkLeftShift]) = original;
            SetKeyboardState(state);
        }
    }

    [DllImport("user32.dll")]
    private static extern bool GetKeyboardState([Out] byte[] state);

    [DllImport("user32.dll")]
    private static extern bool SetKeyboardState(byte[] state);

    private static Button CheckButtons(Dialog box)
    {
        var yes = (Button)box.Template.FindName("PART_MessageBoxPrimaryButton", box);
        var no = (Button)box.Template.FindName("PART_MessageBoxCloseButton", box);
        Assert(no.IsDefault && !yes.IsDefault && no.IsKeyboardFocused, "No is initially focused and the default button.");
        return no;
    }

    private static void SaveDialogImage(Dialog box, string directory, string theme)
    {
        var visual = (FrameworkElement)VisualTreeHelper.GetChild(box, 0);
        var dpi = VisualTreeHelper.GetDpi(visual);
        var bitmap = new RenderTargetBitmap((int)Math.Ceiling(visual.ActualWidth * dpi.DpiScaleX),
            (int)Math.Ceiling(visual.ActualHeight * dpi.DpiScaleY), dpi.PixelsPerInchX, dpi.PixelsPerInchY, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(bitmap));
        Directory.CreateDirectory(directory);
        using var stream = File.Create(Path.Combine(directory, $"shift-delete-{theme.ToLowerInvariant()}.png"));
        encoder.Save(stream);
    }
}
