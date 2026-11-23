using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckBreadcrumbEditing(Application app, string root, string theme)
    {
        var service = FakeService(Path.Combine(root, "breadcrumb-edit-" + theme + ".json"));
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var first = Path.Combine(root, "初期フォルダー " + theme);
        var next = Path.Combine(root, "移動先 with spaces " + theme);
        Directory.CreateDirectory(first); Directory.CreateDirectory(next);
        var tab = (ExplorerTab)typeof(ExplorerPageViewModel).GetMethod("CreateTabInternal", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.Invoke(owner, new object?[] { null, true })!;
        Models.Add(tab.ViewModel); owner.Tabs.Add(tab); tab.IsItemsLoaded = true;
        Await(tab.ViewModel.NavigateToDirectoryAsync(first, addToHistory: false)); owner.SelectedTab = tab;
        var page = new ExplorerPage(owner);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            CheckBreadcrumbActionAppearance(page, 1);
            var breadcrumb = Descendants<OverflowBreadcrumbBar>(page).Single(b => b.IsVisible);
            breadcrumb.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Mouse.MouseDownEvent }); Pump();
            var editor = Descendants<TextBox>(page).Single(t => t.IsVisible && t.Name.StartsWith("PathTextBox"));
            editor.SetCurrentValue(TextBox.TextProperty, next);
            var enter = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Enter) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            Assert(ReferenceEquals(Keyboard.FocusedElement, editor), "Editing owns keyboard focus");
            InputManager.Current.ProcessInput(enter);
            WaitForTags(() => !editor.IsVisible); Pump();
            Assert(tab.CurrentPath == next && !editor.IsVisible, theme + ": routed Enter commits the latest input and returns to breadcrumbs");
            Assert(Descendants<DataGrid>(page).Any(g => g.IsKeyboardFocusWithin && ReferenceEquals(g.DataContext, tab)),
                theme + ": committing the address returns keyboard focus to the file list");

            const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
            object State(TextBox text) => typeof(ExplorerPage).GetMethod("GetPathEditState", hidden)!.Invoke(page, [text])!;
            bool Busy(TextBox text) => (bool)State(text).GetType().GetField("Committing")!.GetValue(State(text))!;
            KeyEventArgs Press(TextBox text, Key value)
            {
                var args = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, value) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                text.RaiseEvent(args);
                if (!args.Handled) { args.RoutedEvent = Keyboard.KeyDownEvent; text.RaiseEvent(args); }
                return args;
            }
            void Select(ExplorerTab value)
            {
                if (!owner.IsSplitPaneEnabled) owner.SelectedTab = value;
                else if (owner.LeftPaneTabs.Contains(value)) { owner.SelectedLeftPaneTab = value; owner.ActivePane = 0; }
                else { owner.SelectedRightPaneTab = value; owner.ActivePane = 2; }
                Pump();
            }
            TextBox Begin(ExplorerTab value, string route)
            {
                Select(value);
                var text = Descendants<TextBox>(page).Single(t => t.Name.StartsWith("PathTextBox") && t.Parent is Grid g && g.IsVisible && ReferenceEquals(g.DataContext, value));
                var grid = (Grid)text.Parent;
                var bar = Descendants<OverflowBreadcrumbBar>(grid).Single();
                if (route == "余白") bar.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Mouse.MouseDownEvent });
                else if (route == "現在名") bar.Children.OfType<Button>().Last(b => b.CommandParameter is string).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                else if (route == "ペン") grid.Children.OfType<Button>().Single(b => b.Name.StartsWith("EditPathButton")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                else
                {
                    var view = Descendants<TabControl>(page).Single(v => v.IsVisible && ReferenceEquals(v.SelectedItem, value)); view.Focus(); Pump();
                    Assert((bool)typeof(ExplorerPage).GetMethod("TryBeginPathEditingShortcut", hidden)!.Invoke(page,
                        route == "Ctrl+L" ? [Key.L, ModifierKeys.Control] : [Key.D, ModifierKeys.Alt])!, "Address shortcut recognized");
                }
                Pump();
                Assert(text.IsVisible && text.Tag == value && text.Text == value.CurrentPath && text.SelectionLength == text.Text.Length, theme + route + ": entry captures its own full path");
                Assert(text.GetBindingExpression(TextBox.TextProperty) != null, "Editing preserves OneWay binding");
                return text;
            }
            foreach (var route in new[] { "余白", "現在名", "ペン", "Ctrl+L", "Alt+D" })
            {
                var text = Begin(tab, route);
                string before = tab.CurrentPath, destination = before == first ? next : first;
                int history = ((Stack<string>)GetField(tab.ViewModel, "_backHistory")!).Count;
                text.SetCurrentValue(TextBox.TextProperty, destination);
                Assert(tab.CurrentPath == before, "Unconfirmed input does not change path");
                Press(text, Key.Enter); WaitForTags(() => !Busy(text)); Pump();
                Assert(tab.CurrentPath == destination && !text.IsVisible && ((Stack<string>)GetField(tab.ViewModel, "_backHistory")!).Count == history + 1, theme + route + ": latest input navigates once and adds history");
            }
            void CheckTagEditingBlocked(ExplorerTab value)
            {
                Select(value);
                var staleEditor = Begin(value, "ペン");
                value.ViewModel.CurrentPath = "tag:mvvm"; value.ViewModel.IsTagView = true; Pump();
                var rows = value.ViewModel.Items.ToArray();
                staleEditor.SetCurrentValue(TextBox.TextProperty, "tag:mvv");
                Press(staleEditor, Key.Enter); Pump();
                Assert(!staleEditor.IsVisible && value.CurrentPath == "tag:mvvm", "An editor opened before a tag view cannot change its key");
                var grid = (Grid)staleEditor.Parent;
                var bar = Descendants<OverflowBreadcrumbBar>(grid).Single();
                var pen = grid.Children.OfType<Button>().Single(b => b.Name.StartsWith("EditPathButton"));
                Assert(!pen.IsEnabled, "Tag view disables the path editing pen");
                foreach (var route in new[] { "余白", "現在名", "ペン", "Ctrl+L", "Alt+D" })
                {
                    if (route == "余白") bar.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Mouse.MouseDownEvent });
                    else if (route == "現在名") bar.Children.OfType<Button>().Last(b => b.CommandParameter is string).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    else if (route == "ペン") Invoke(page, "EditPathButton_Click", pen, new RoutedEventArgs(Button.ClickEvent));
                    else
                    {
                        Descendants<TabControl>(page).Single(v => v.IsVisible && ReferenceEquals(v.SelectedItem, value)).Focus(); Pump();
                        typeof(ExplorerPage).GetMethod("TryBeginPathEditingShortcut", hidden)!.Invoke(page,
                            route == "Ctrl+L" ? [Key.L, ModifierKeys.Control] : [Key.D, ModifierKeys.Alt]);
                    }
                    Pump();
                    Assert(!staleEditor.IsVisible && value.CurrentPath == "tag:mvvm" && value.ViewModel.Items.SequenceEqual(rows), "Tag path and results remain unchanged: " + route);
                }
                Await(value.ViewModel.NavigateToDirectoryAsync(first)); Pump();
                Assert(pen.IsEnabled, "Returning to a folder restores path editing");
            }
            CheckTagEditingBlocked(tab);
            var suppliedPath = Environment.GetEnvironmentVariable("FASTEXPLORER_BREADCRUMB_TEST_PATH");
            if (!string.IsNullOrWhiteSpace(suppliedPath))
            {
                Assert(Directory.Exists(suppliedPath), "Supplied regression path exists");
                var suppliedEditor = Begin(tab, "余白");
                suppliedEditor.SetCurrentValue(TextBox.TextProperty, suppliedPath);
                Press(suppliedEditor, Key.Enter); WaitForTags(() => !Busy(suppliedEditor)); Pump();
                Assert(tab.CurrentPath == suppliedPath && !suppliedEditor.IsVisible, theme + ": supplied real path navigates from trailing whitespace");
                Console.WriteLine("PASS supplied Breadcrumb path (" + theme + "): " + tab.CurrentPath);
            }
            var same = Begin(tab, "余白");
            int sameHistory = ((Stack<string>)GetField(tab.ViewModel, "_backHistory")!).Count;
            Press(same, Key.Enter); WaitForTags(() => !Busy(same)); Pump();
            Assert(!same.IsVisible && ((Stack<string>)GetField(tab.ViewModel, "_backHistory")!).Count == sameHistory, "Same path adds no history");
            var cancelled = Begin(tab, "現在名"); cancelled.SetCurrentValue(TextBox.TextProperty, next + "-discard");
            string unchanged = tab.CurrentPath; Press(cancelled, Key.Escape);
            Assert(!cancelled.IsVisible && tab.CurrentPath == unchanged && cancelled.Text == unchanged, "Escape discards the draft");

            var ime = Begin(tab, "ペン"); ime.SetCurrentValue(TextBox.TextProperty, unchanged == first ? next : first);
            var composition = new TextComposition(InputManager.Current, ime, "日本語");
            ime.RaiseEvent(new TextCompositionEventArgs(Keyboard.PrimaryDevice, composition) { RoutedEvent = TextCompositionManager.PreviewTextInputStartEvent });
            Press(ime, Key.Enter);
            Assert(ime.IsVisible && !Busy(ime) && tab.CurrentPath == unchanged, "IME conversion Enter does not navigate");
            ime.RaiseEvent(new TextCompositionEventArgs(Keyboard.PrimaryDevice, composition) { RoutedEvent = TextCompositionManager.PreviewTextInputEvent });
            string afterComposition = ime.Text;
            Press(ime, Key.Enter); WaitForTags(() => !Busy(ime)); Pump();
            Assert(!ime.IsVisible && tab.CurrentPath == afterComposition, "Enter after composition commits the path");

            void Invalid(string invalid)
            {
                var text = Begin(tab, "余白"); text.SetCurrentValue(TextBox.TextProperty, invalid);
                string priorPath = tab.CurrentPath; var priorHistory = ((Stack<string>)GetField(tab.ViewModel, "_backHistory")!).ToArray();
                var timer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(20) };
                Exception? failure = null; int dialogs = 0;
                timer.Tick += (_, _) =>
                {
                    var dialog = app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().FirstOrDefault();
                    if (dialog == null) return;
                    timer.Stop(); dialog.Left = -10000; dialog.Top = -10000; dialogs++;
                    try
                    {
                        Assert(text.IsVisible && text.Text == invalid, "Error dialog retains the input editor");
                        Press(text, Key.Enter);
                        Assert(app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().Count() == 1, "Repeated Enter does not open another error dialog");
                    }
                    catch (Exception ex) { failure = ex; }
                    finally { ((Window)dialog).Close(); }
                };
                timer.Start();
                try { Press(text, Key.Enter); WaitForTags(() => !Busy(text)); }
                finally { timer.Stop(); }
                if (failure != null) throw failure;
                Assert(dialogs == 1 && text.IsVisible && text.Text == invalid && tab.CurrentPath == priorPath && priorHistory.SequenceEqual((Stack<string>)GetField(tab.ViewModel, "_backHistory")!), "Invalid path leaves path/history unchanged and permits correction");
                Press(text, Key.Escape);
            }
            Invalid(Path.Combine(root, "不存在"));
            var file = Path.Combine(root, "not-a-folder.txt"); File.WriteAllText(file, "fixture"); Invalid(file);

            var repeated = Begin(tab, "Ctrl+L"); repeated.SetCurrentValue(TextBox.TextProperty, tab.CurrentPath == first ? next : first);
            int generation = (int)GetField(tab.ViewModel, "_tagRefreshGeneration")!;
            Press(repeated, Key.Enter); Press(repeated, Key.Enter); WaitForTags(() => !Busy(repeated));
            Assert((int)GetField(tab.ViewModel, "_tagRefreshGeneration")! == generation + 1, "Repeated Enter issues only one navigation");

            owner.LockTabCommand.Execute(tab); Pump();
            var locked = Begin(tab, "Alt+D"); string fixedPath = tab.CurrentPath;
            var fixedHistory = ((Stack<string>)GetField(tab.ViewModel, "_backHistory")!).ToArray();
            int count = owner.Tabs.Count; string lockedDestination = fixedPath == first ? next : first;
            locked.SetCurrentValue(TextBox.TextProperty, lockedDestination); Press(locked, Key.Enter); WaitForTags(() => !Busy(locked)); Pump();
            Assert(tab.IsLocked && tab.CurrentPath == fixedPath && fixedHistory.SequenceEqual((Stack<string>)GetField(tab.ViewModel, "_backHistory")!) && owner.Tabs.Count == count + 1 && owner.SelectedTab != tab && !owner.SelectedTab!.IsLocked && owner.SelectedTab.CurrentPath == lockedDestination, "Locked Single source opens one unlocked tab and retains history");
            owner.UnlockTabCommand.Execute(tab); Select(tab);
            owner.ToggleSplitPaneCommand.Execute(null); Pump();
            var right = owner.SelectedRightPaneTab!;
            Await(right.ViewModel.NavigateToDirectoryAsync(first, addToHistory: false)); right.IsItemsLoaded = true; Pump();
            CheckBreadcrumbActionAppearance(page, 2);
            foreach (var source in new[] { tab, right })
            {
                CheckTagEditingBlocked(source);
                var opposite = source == tab ? right : tab;
                string oppositePath = opposite.CurrentPath;
                foreach (var route in new[] { "余白", "現在名", "ペン", "Ctrl+L", "Alt+D" })
                {
                    var editing = Begin(source, route);
                    string destination = source.CurrentPath == first ? next : first;
                    editing.SetCurrentValue(TextBox.TextProperty, destination);
                    owner.ActivePane = source == tab ? 2 : 0;
                    Press(editing, Key.Enter); WaitForTags(() => !Busy(editing)); Pump();
                    Assert(source.CurrentPath == destination && opposite.CurrentPath == oppositePath && !editing.IsVisible, "Split breadcrumb retains its owning tab after active pane changes: " + route);
                }
                TextBox text;
                owner.LockTabCommand.Execute(source); Pump(); text = Begin(source, "ペン");
                fixedPath = source.CurrentPath; fixedHistory = ((Stack<string>)GetField(source.ViewModel, "_backHistory")!).ToArray();
                var collection = source == tab ? owner.LeftPaneTabs : owner.RightPaneTabs; count = collection.Count;
                text.SetCurrentValue(TextBox.TextProperty, fixedPath == first ? next : first);
                owner.ActivePane = source == tab ? 2 : 0;
                Press(text, Key.Enter); WaitForTags(() => !Busy(text)); Pump();
                Assert(collection.Count == count + 1 && source.CurrentPath == fixedPath && fixedHistory.SequenceEqual((Stack<string>)GetField(source.ViewModel, "_backHistory")!) && collection.Any(t => t != source && !t.IsLocked && t.CurrentPath == (fixedPath == first ? next : first)), "Locked Split input creates the destination in its original pane");
                owner.UnlockTabCommand.Execute(source);
            }

            Select(tab);
            var network = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
            typeof(ExplorerViewModel).GetProperty("NetworkItemsLoader", hidden)!.SetValue(tab.ViewModel,
                (Func<string, CancellationToken, Task<IReadOnlyList<FileSystemItem>>>)((_, _) => network.Task));
            var unc = Begin(tab, "現在名"); string oldPath = tab.CurrentPath; unc.SetCurrentValue(TextBox.TextProperty, @"\\BreadcrumbTestServer\");
            Press(unc, Key.Enter); Pump();
            Assert(Busy(unc) && tab.CurrentPath == oldPath, "Pending UNC navigation does not publish an unverified path");
            network.SetResult(Array.Empty<FileSystemItem>()); WaitForTags(() => !Busy(unc)); Pump();
            Assert(!unc.IsVisible && tab.CurrentPath.TrimEnd('\\') == @"\\BreadcrumbTestServer", "UNC path normalization succeeds through the common loader");
            int errors = 0;
            typeof(ExplorerViewModel).GetProperty("NetworkItemsLoader", hidden)!.SetValue(tab.ViewModel,
                (Func<string, CancellationToken, Task<IReadOnlyList<FileSystemItem>>>)((_, _) => Task.FromException<IReadOnlyList<FileSystemItem>>(new UnauthorizedAccessException("Fixture access denied"))));
            typeof(ExplorerViewModel).GetProperty("NetworkErrorNotifier", hidden)!.SetValue(tab.ViewModel,
                (Func<string, Task>)(_ => { errors++; return Task.CompletedTask; }));
            var denied = Begin(tab, "ペン"); oldPath = tab.CurrentPath; denied.SetCurrentValue(TextBox.TextProperty, @"\\DeniedTestServer");
            Press(denied, Key.Enter); WaitForTags(() => !Busy(denied)); Pump();
            Assert(errors == 1 && denied.IsVisible && denied.Text == @"\\DeniedTestServer" && tab.CurrentPath == oldPath, "Denied UNC path uses one existing error report and retains the old path/input");
            Press(denied, Key.Escape);

            Await(tab.ViewModel.NavigateToDirectoryAsync(first)); Pump();
            var restoreRace = Begin(tab, "余白");
            var gate = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
            typeof(ExplorerViewModel).GetProperty("NetworkItemsLoader", hidden)!.SetValue(tab.ViewModel,
                (Func<string, CancellationToken, Task<IReadOnlyList<FileSystemItem>>>)((_, _) => gate.Task));
            tab.IsItemsLoaded = false;
            // Reserve a lazy restoration, then enter a new path before it reaches Loaded priority.
            Invoke(owner, "HandleTabSelectionChanged", tab, null!);
            restoreRace.SetCurrentValue(TextBox.TextProperty, @"\\DeferredEditServer");
            Press(restoreRace, Key.Enter);
            var explicitRequest = GetField(tab.ViewModel, "_activeNavigationTask");
            Pump();
            Assert(ReferenceEquals(GetField(tab.ViewModel, "_activeNavigationTask"), explicitRequest) && tab.CurrentPath == first && Busy(restoreRace), "Queued restoration cannot replace a newer pending address request");
            gate.SetResult(Array.Empty<FileSystemItem>()); WaitForTags(() => !Busy(restoreRace)); Pump();
            Assert(tab.CurrentPath == @"\\DeferredEditServer" && tab.IsItemsLoaded && !restoreRace.IsVisible, "Address navigation survives deferred restoration and marks the loaded tab");
        }
        finally
        {
            foreach (var dialog in app.Windows.OfType<Wpf.Ui.Controls.MessageBox>().ToArray()) ((Window)dialog).Close();
            window.Close(); Pump();
            foreach (var value in owner.Tabs.Concat(owner.LeftPaneTabs).Concat(owner.RightPaneTabs))
                if (!Models.Contains(value.ViewModel)) Models.Add(value.ViewModel);
        }
    }

    private static void CheckBreadcrumbActionAppearance(ExplorerPage page, int paneCount)
    {
        var buttons = Descendants<Button>(page).Where(button => button.IsVisible &&
            button.Name is "HomeButton" or "HomeButtonNormal" or "EditPathButton" or "EditPathButtonNormal").ToArray();
        Assert(buttons.Length == 2 * paneCount, "Each breadcrumb has both navigation buttons");
        Keyboard.ClearFocus();
        Pump();
        foreach (var button in buttons)
        {
            var surface = (Border)button.Template.FindName("ContentBorder", button);
            var highlight = button.FindResource("SubtleFillColorSecondaryBrush");
            Assert(surface.Background is SolidColorBrush { Color.A: 0 } && surface.BorderBrush is SolidColorBrush { Color.A: 0 },
                "Breadcrumb navigation buttons have no visible background or frame at rest");
            Assert(Equals(System.Windows.Automation.AutomationProperties.GetName(button), button.ToolTip),
                "The icon-only breadcrumb button has an accessible name");
            var point = button.TranslatePoint(new Point(2, button.ActualHeight / 2), page);
            Assert(HitsControl(page.InputHitTest(point) as DependencyObject, button), "The padded area still responds to clicks");
            SetTabHover(button, true);
            Assert(Equals(surface.Background, highlight), "Hover highlights the breadcrumb button");
            SetTabHover(button, false);
            Keyboard.Focus(button);
            Pump();
            Assert(button.IsKeyboardFocused && Equals(surface.Background, highlight), "Keyboard focus highlights the breadcrumb button");
            Keyboard.ClearFocus();
            Pump();
        }
    }
}
