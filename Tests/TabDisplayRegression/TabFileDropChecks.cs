using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;

internal static partial class Program
{
    private static void CheckTabFileDrops(string root, string theme)
    {
        foreach (var mode in Enum.GetValues<TabDisplayMode>())
        {
            bool split = theme == "Dark";
            string fixture = Path.Combine(root, "file-drop-" + theme + "-" + mode);
            string source = Directory.CreateDirectory(Path.Combine(fixture, "source")).FullName;
            string target = Directory.CreateDirectory(Path.Combine(fixture, "target")).FullName;
            string child = Directory.CreateDirectory(Path.Combine(source, "folder", "child")).FullName;
            string copy = Path.Combine(source, "copy.txt");
            string move = Path.Combine(source, "move.txt");
            string folder = Path.GetDirectoryName(child)!;
            File.WriteAllText(copy, "copy contents");
            File.WriteAllText(move, "move contents");
            File.WriteAllText(Path.Combine(folder, "nested.txt"), "folder contents");

            Assert(TabFileDrop.Validate([copy], source, CancellationToken.None) == null, "Same folder rejects drop");
            Assert(TabFileDrop.Validate([folder], child, CancellationToken.None) == null, "Descendant rejects drop");
            Assert(TabFileDrop.Validate([copy], Path.Combine(fixture, "missing"), CancellationToken.None) == null, "Missing target rejects drop");
            Assert(TabFileDrop.Validate([move], copy, CancellationToken.None) == null, "A regular file cannot be the target");
            Assert(TabFileDrop.GetEffect([copy], target, DragDropKeyStates.ShiftKey, DragDropEffects.Copy) == DragDropEffects.None,
                "Copy-only drag rejects Shift");
            Assert(TabFileDrop.GetEffect([copy], target, DragDropKeyStates.None, DragDropEffects.Copy | DragDropEffects.Move) == DragDropEffects.Move,
                "Same-drive drag defaults to move");
            var preference = new DataObject("Preferred DropEffect", new MemoryStream(BitConverter.GetBytes((int)DragDropEffects.Copy)));
            Assert(FileDropInput.WithShellPreference(preference, DragDropKeyStates.None) == DragDropKeyStates.ControlKey &&
                FileDropInput.WithShellPreference(preference, DragDropKeyStates.ShiftKey) == DragDropKeyStates.ShiftKey,
                "Shell preference supplies the default and explicit modifiers take precedence");
            if (theme == "Light" && mode == TabDisplayMode.Top)
                CheckTabFileDropValidation(fixture, copy, target);

            var settings = FakeService(Path.Combine(fixture, "settings.json"));
            settings.GetSettings().IsSplitPaneEnabled = split;
            settings.GetSettings().TabDisplayMode = mode;
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: settings)
            {
                IsSplitPaneEnabled = split, TabDisplayMode = mode
            };
            ExplorerTab Create(string path)
            {
                var tab = Tab(Path.GetFileName(path), settings);
                tab.ViewModel.IsHomePage = false;
                tab.ViewModel.ViewMode = ViewMode.Details;
                tab.ViewModel.CurrentPath = tab.CurrentPath = path;
                tab.IsItemsLoaded = true;
                return tab;
            }
            var sourceTab = Create(source);
            var targetTab = Create(target);
            targetTab.ViewModel.IsDownloadsView = mode == TabDisplayMode.Top;
            var other = Create(fixture);
            var targets = split ? vm.RightPaneTabs : vm.Tabs;
            var groups = split ? vm.RightPaneTabGroups : vm.TabGroups;
            groups.Add(new TabGroup { Id = "files", Header = "Files", Color = Colors.SteelBlue });
            targetTab.GroupId = "files";
            targetTab.IsLocked = true;
            targets.Add(targetTab);
            if (split)
            {
                targets.Add(other);
                vm.LeftPaneTabs.Add(sourceTab);
                vm.SelectedLeftPaneTab = sourceTab;
                vm.SelectedRightPaneTab = other;
                vm.ActivePane = 0;
            }
            else
            {
                targets.Add(sourceTab);
                vm.SelectedTab = sourceTab;
            }
            var page = new ExplorerPage(vm);
            SetField(page, "_cachedWindowSettingsService", settings);
            var window = new Window { Content = page, Width = 1200, Height = 650, Left = -10000, Top = -10000,
                ShowActivated = false, ShowInTaskbar = false };
            try
            {
                window.Show();
                Pump();
                var owner = Descendants<TabView>(page).Single(view => ReferenceEquals(view.ItemsSource, targets));
                FrameworkElement Header() => mode == TabDisplayMode.Top
                    ? (FrameworkElement)owner.ItemContainerGenerator.ContainerFromItem(targetTab)
                    : Descendants<ListBoxItem>(page).Single(row => row.IsVisible && row.DataContext == targetTab);
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic)
                    .Single(candidate => candidate.GetParameters().Length == 5);
                DragEventArgs Raise(IDataObject data, RoutedEvent routed, DragDropKeyStates keys)
                {
                    var header = Header();
                    var point = new Point(header.ActualWidth / 2, header.ActualHeight / 2);
                    var args = (DragEventArgs)constructor.Invoke([data, keys, DragDropEffects.Copy | DragDropEffects.Move, header, point]);
                    args.RoutedEvent = routed;
                    header.RaiseEvent(args);
                    return args;
                }
                void WaitUntil(Func<bool> ready, string message)
                {
                    var elapsed = Stopwatch.StartNew();
                    while (!ready() && elapsed.Elapsed < TimeSpan.FromSeconds(8))
                    {
                        Pump();
                        Thread.Sleep(10);
                    }
                    Assert(ready(), theme + " " + mode + ": " + message);
                }
                var data = new DataObject(DataFormats.FileDrop, new[] { copy, folder });
                var before = targets.ToArray();
                var selected = owner.SelectedItem;
                Raise(data, UIElement.PreviewDragEnterEvent, DragDropKeyStates.ControlKey);
                Assert(owner.SelectedItem == selected, "Entering the header keeps selection");
                Raise(data, UIElement.PreviewDragLeaveEvent, DragDropKeyStates.ControlKey);
                var quiet = Stopwatch.StartNew();
                WaitUntil(() => quiet.ElapsedMilliseconds >= 800, "short hover elapsed");
                Assert(owner.SelectedItem == selected && !ExplorerPage.GetIsTabFileDropTarget(Header()), "Leave cancels hover and clears feedback");
                Raise(data, UIElement.PreviewDragEnterEvent, DragDropKeyStates.ControlKey);
                WaitUntil(() => owner.SelectedItem == targetTab, "700 ms hover selects the target tab");
                Assert(!split || (vm.ActivePane == 2 && vm.SelectedLeftPaneTab == sourceTab), "Split hover activates only the header's pane");
                Assert(!File.Exists(Path.Combine(target, "copy.txt")), "Hover does not transfer");
                CheckFileDragFeedbackCleanup(page, targetTab, data, constructor);
                var drop = Raise(data, UIElement.PreviewDropEvent, DragDropKeyStates.ControlKey);
                Assert(drop.Handled && drop.Effects == DragDropEffects.None, "Pending external transfer gives the source no destructive completion effect");
                WaitUntil(() => File.Exists(Path.Combine(target, "folder", "nested.txt")), "mixed file/folder copy to the hovered header");
                Assert(File.Exists(copy) && Directory.Exists(folder) && File.ReadAllText(Path.Combine(target, "copy.txt")) == "copy contents",
                    "Copy preserves source items and file contents");
                Raise(new DataObject(DataFormats.FileDrop, new[] { move }), UIElement.PreviewDropEvent, DragDropKeyStates.ShiftKey);
                WaitUntil(() => File.Exists(Path.Combine(target, "move.txt")) && !File.Exists(move), "Shift-drop moves the file");
                Assert(targets.SequenceEqual(before) && targetTab.IsLocked && targetTab.GroupId == "files" &&
                    !ExplorerPage.GetIsTabFileDropTarget(Header()), "File drop preserves order, group and lock and clears feedback");
            }
            finally { window.Close(); Pump(); }
        }
    }

    private static void CheckFileDragFeedbackCleanup(ExplorerPage page, ExplorerTab targetTab, IDataObject data,
        ConstructorInfo dragEventConstructor)
    {
        var grid = Descendants<System.Windows.Controls.DataGrid>(page).Single(candidate => candidate.IsVisible &&
            ReferenceEquals(candidate.DataContext, targetTab));
        var behavior = Type.GetType("Chappy.Wpf.Controls.Behaviors.DataGridDragDropBehavior, Chappy.Wpf.Controls",
            throwOnError: true)!;
        var complete = (Action?)behavior.GetMethod("GetOnDropComplete")!.Invoke(null, [grid]);
        Assert(complete != null, "The selected tab's grid has a drag-source completion callback");

        var show = typeof(ExplorerPage).GetMethod("ShowDragDropTextPopup", BindingFlags.Instance | BindingFlags.NonPublic)!;
        Popup ShowFeedback()
        {
            show.Invoke(page, ["Move to folder", grid.PointToScreen(new Point(10, 10))]);
            var popup = (Popup)GetField(page, "_dragDropTextPopup")!;
            Assert(popup.IsOpen, "File drag feedback is visible");
            return popup;
        }

        void Raise(RoutedEvent routedEvent)
        {
            var args = (DragEventArgs)dragEventConstructor.Invoke(
                [data, DragDropKeyStates.LeftMouseButton, DragDropEffects.Move, grid, new Point(10, 10)]);
            args.RoutedEvent = routedEvent;
            grid.RaiseEvent(args);
        }

        var feedback = ShowFeedback();
        Raise(UIElement.DragLeaveEvent);
        Raise(UIElement.DragEnterEvent);
        Pump();
        Assert(feedback.IsOpen, "Moving between children of a details grid keeps file drag feedback open");

        Raise(UIElement.DragLeaveEvent);
        complete!();
        complete();
        Assert(!feedback.IsOpen, "Drag-source completion closes feedback without a target Drop event");

        ShowFeedback();
        Pump();
        Assert(feedback.IsOpen, "A completed drag leaves no pending cleanup that could close the next popup");

        Raise(UIElement.DragLeaveEvent);
        Pump();
        Assert(!feedback.IsOpen, "Leaving the details grid closes feedback before drag completion");
    }

    private static void CheckTabFileDropValidation(string fixture, string source, string destination)
    {
        var denied = Directory.CreateDirectory(Path.Combine(fixture, "write-denied"));
        using var identity = WindowsIdentity.GetCurrent();
        var restricted = denied.GetAccessControl();
        var rule = new FileSystemAccessRule(identity.User!, FileSystemRights.CreateFiles, AccessControlType.Deny);
        restricted.AddAccessRule(rule);
        denied.SetAccessControl(restricted);
        try
        {
            var applied = denied.GetAccessControl().GetAccessRules(true, false, typeof(SecurityIdentifier))
                .OfType<FileSystemAccessRule>().Any(entry => entry.IdentityReference == identity.User &&
                    entry.AccessControlType == AccessControlType.Deny && entry.FileSystemRights.HasFlag(FileSystemRights.CreateFiles));
            if (applied)
                Assert(TabFileDrop.Validate([source], denied.FullName, CancellationToken.None) == null,
                    "A directory that denies file creation is rejected");
            else Console.WriteLine("SKIP: this environment did not persist the fixture's deny ACL.");
        }
        finally
        {
            restricted.RemoveAccessRuleSpecific(rule);
            denied.SetAccessControl(restricted);
        }

        string bulk = Directory.CreateDirectory(Path.Combine(fixture, "bulk")).FullName;
        var paths = Enumerable.Range(0, 1001).Select(index => Path.Combine(bulk, $"file-{index}.txt")).ToArray();
        foreach (string path in paths) File.WriteAllText(path, string.Empty);
        var location = TabFileDrop.Validate(paths, destination, CancellationToken.None);
        Assert(location is { IsCurrent: true }, "A drop with 1001 files validates");
        Directory.Move(destination, destination + "-old");
        Directory.CreateDirectory(destination);
        Assert(location is { IsCurrent: false }, "An already validated destination cannot be replaced before transfer");
    }
}
