using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Views.Pages;
using NavigationViewPaneDisplayMode = Wpf.Ui.Controls.NavigationViewPaneDisplayMode;

internal static partial class Program
{
    private static StartupNavigationView HostRenameInNavigation(Window window)
    {
        var navigation = new StartupNavigationView { PaneDisplayMode = NavigationViewPaneDisplayMode.Left };
        window.Content = navigation;
        var overlay = typeof(ExplorerPage).Assembly.GetType("FastExplorer.Controls.NavigationPaneOverlay")!;
        Activator.CreateInstance(overlay, BindingFlags.Instance | BindingFlags.NonPublic, null, [window, navigation], null);
        return navigation;
    }

    private static void CheckRenameNavigationEscape(Window window, StartupNavigationView navigation, ExplorerPage page, ExplorerTab tab)
    {
        var grid = Descendants<FrameworkElement>(page).Single(element => element.IsVisible &&
            ReferenceEquals(element.DataContext, tab) && (element is DataGrid ||
                AutomationProperties.GetAutomationId(element) == "FastDataGridTrial"));
        var standard = grid as DataGrid;
#if FASTDATAGRID_DETAILS
        if (Environment.GetEnvironmentVariable("FASTEXPLORER_FASTDATAGRID") == "1")
            Assert(standard is null, "The navigation fixture uses FastDataGrid when it is enabled");
#endif
        var items = tab.ViewModel.Items.ToArray();
        var selectedItem = grid.GetType().GetProperty("SelectedItem")!;
        TextBox? Editor() => standard is not null ? (TextBox?)GetField(page, "_renameTextBox") :
            Descendants<TextBox>(page).SingleOrDefault(box => AutomationProperties.GetAutomationId(box) == "FastDataGridTrialRename");

        var hwnd = new WindowInteropHelper(window).Handle;
        var windowKeys = new List<(Key Key, bool Repeat, bool Handled)>();
        KeyEventHandler observe = (_, e) => windowKeys.Add((e.Key, e.IsRepeat, e.Handled));
        window.AddHandler(Keyboard.PreviewKeyDownEvent, observe, true);

        // Feed native keyboard messages to the test HWND so WPF supplies focus routing,
        // Handled propagation, and IsRepeat just as it does for keyboard input.
        void SendKey(Key key, bool up = false, bool repeat = false)
        {
            const uint keyDown = 0x0100, keyUp = 0x0101;
            int keyFlags = up ? unchecked((int)0xC0000001) : repeat ? 0x40000001 : 1;
            SendRenameTestKey(hwnd, up ? keyUp : keyDown, KeyInterop.VirtualKeyFromKey(key), keyFlags);
        }

        void Tap(Key key)
        {
            SendKey(key);
            SendKey(key, up: true);
            Pump();
        }

        TextBox Start(FileSystemItem item, string draft)
        {
            window.Activate();
            selectedItem.SetValue(grid, item);
            grid.Focus();
            Tap(Key.F2);
            var editor = Editor();
            Assert(editor is { IsKeyboardFocused: true }, "Routed F2 focuses the inline editor");
            editor!.Text = draft;
            return editor;
        }

        try
        {
            Assert(items.Length == 2 && items.Count(item => item.IsDirectory) == 1, "File and directory fixtures are loaded");
            foreach (var item in items)
            foreach (bool paneOpen in new[] { true, false })
            {
                navigation.IsPaneOpen = paneOpen;
                var oldPath = item.FullPath;
                var draft = "cancelled-" + item.Name;
                var draftPath = Path.Combine(Path.GetDirectoryName(oldPath)!, draft);
                Start(item, draft);
                windowKeys.Clear();
                SendKey(Key.Escape);
                Pump();
                Assert(windowKeys.SequenceEqual(new[] { (Key.Escape, false, true) }), "The first Escape is handled during the Window preview route");
                bool renameActive = Editor() != null;
                Assert(!renameActive && Path.Exists(oldPath) && !Path.Exists(draftPath) &&
                    navigation.IsPaneOpen == paneOpen,
                    $"Escape cancels rename and preserves navigation state (wasOpen={paneOpen}, isOpen={navigation.IsPaneOpen}, renameActive={renameActive}, item={item.Name})");
                Assert(ReferenceEquals(selectedItem.GetValue(grid), item) &&
                    (standard is null || ReferenceEquals(standard.CurrentCell.Item, item)) &&
                    grid.IsKeyboardFocusWithin, "Rename cancellation restores the original selection and focus");

                SendKey(Key.Escape, repeat: true);
                SendKey(Key.Escape, repeat: true);
                Pump();
                Assert(windowKeys.Skip(1).SequenceEqual(new[] { (Key.Escape, true, true), (Key.Escape, true, true) }) &&
                    navigation.IsPaneOpen == paneOpen, "Holding Escape consumes repeats after cancelling the rename");
                SendKey(Key.Escape, up: true);
                Tap(Key.Escape);
                Assert(!navigation.IsPaneOpen && windowKeys[^1] == (Key.Escape, false, paneOpen),
                    "A fresh Escape closes the open pane or leaves Escape available when the pane is closed");
                if (!paneOpen && standard is not null)
                    Assert(standard.SelectedItems.Count == 0, "Escape still clears selection with navigation closed");
            }

            navigation.IsPaneOpen = true;
            var file = items.Single(item => !item.IsDirectory);
            if (standard is null)
            {
                var editor = Start(file, "cancelled-ime.txt");
                editor.RaiseEvent(new TextCompositionEventArgs(Keyboard.PrimaryDevice,
                    new TextComposition(InputManager.Current, editor, ""))
                    { RoutedEvent = TextCompositionManager.PreviewTextInputStartEvent });
                Tap(Key.Escape);
                Assert(ReferenceEquals(Editor(), editor) && navigation.IsPaneOpen,
                    "Escape during IME composition leaves both the editor and navigation open");
                Tap(Key.Escape);
                Assert(Editor() is null && navigation.IsPaneOpen,
                    "Escape after IME composition cancels the rename and leaves navigation open");
            }
            var newPath = Path.Combine(Path.GetDirectoryName(file.FullPath)!, "committed.txt");
            Start(file, Path.GetFileName(newPath));
            Tap(Key.Enter);
            if (GetField(page, "_pendingGridRename") is Task pending) Await(pending.WaitAsync(TimeSpan.FromSeconds(10)));
            if (standard is null) SettleColumns(() => file.FullPath == newPath, "FastDataGrid publishes the committed rename");
            Assert(File.Exists(newPath) && Editor() is null && navigation.IsPaneOpen,
                "Enter commits the inline rename and leaves navigation open");
            Tap(Key.Escape);
            Assert(!navigation.IsPaneOpen, "Escape without an active rename closes navigation");
        }
        finally
        {
            SendKey(Key.Escape, up: true);
            window.RemoveHandler(Keyboard.PreviewKeyDownEvent, observe);
        }
    }

    [DllImport("user32.dll", EntryPoint = "SendMessageW", ExactSpelling = true)]
    private static extern nint SendRenameTestKey(nint hwnd, uint message, nint wParam, nint lParam);
}
