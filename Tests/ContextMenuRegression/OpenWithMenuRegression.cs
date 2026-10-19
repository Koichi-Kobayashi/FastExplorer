using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.ShellContextMenu;
using MenuItem = System.Windows.Controls.MenuItem;

internal static class OpenWithMenuRegression
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    static extern uint DragQueryFile(IntPtr drop, uint file, System.Text.StringBuilder text, uint count);
    [DllImport("ole32.dll")]
    static extern void ReleaseStgMedium(ref STGMEDIUM medium);
    const BindingFlags Hidden = BindingFlags.Static | BindingFlags.Instance | BindingFlags.NonPublic;
    static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
    internal static void Run(Window owner, string directory, Action<bool, string> assert)
    {
        var service = typeof(FilesContextMenuWrapper).Assembly.GetType("FastExplorer.Services.OpenWithSession")!;
        var load = service.GetMethod("LoadAsync", Hidden)!;
        void Wait(Func<bool> ready)
        {
            var watch = Stopwatch.StartNew();
            while (!ready() && watch.Elapsed < TimeSpan.FromSeconds(15)) { Pump(); Thread.Sleep(5); }
            assert(ready(), "Open With menu did not settle");
        }
        foreach (var extension in new[] { ".txt", ".md", ".csv", ".fast-explorer-unknown" })
        {
            var path = Path.Combine(directory, "日本語 file name" + extension);
            File.WriteAllText(path, "fixture");
            var task = (Task)load.Invoke(null, new object[] { path, CancellationToken.None, false })!;
            task.GetAwaiter().GetResult();
            var session = task.GetType().GetProperty("Result")!.GetValue(task)!;
            var candidates = ((System.Collections.IEnumerable)service.GetProperty("Candidates", Hidden)!.GetValue(session)!).Cast<object>().ToArray();
            var expected = candidates.Select(c => (string)c.GetType().GetProperty("DisplayName")!.GetValue(c)!).ToArray();
            assert(expected.All(n => !string.IsNullOrWhiteSpace(n)), "Display names must be present");
            var states = candidates.Select(c => (bool)c.GetType().GetProperty("Recommended")!.GetValue(c)!).ToArray();
            assert(!states.SkipWhile(r => r).Any(r => r), "Recommended handlers must come first");
            assert(candidates.Select(c => (int)c.GetType().GetProperty("Id")!.GetValue(c)!).Distinct().Count() == candidates.Length, "Handler identities must remain distinct");
            ((IAsyncDisposable)session).DisposeAsync().AsTask().GetAwaiter().GetResult();
            var disposed = (Task)service.GetMethod("InvokeAsync", Hidden)!.Invoke(session, new object[] { 0, path })!;
            try { disposed.GetAwaiter().GetResult(); assert(false, "Disposed handlers must not execute"); }
            catch (ObjectDisposedException) { assert(true, "Disposed invocation reports an error"); }

            var context = new ContextMenu { PlacementTarget = owner };
            var background = (Brush)Application.Current.FindResource("SolidBackgroundFillColorBaseBrush");
            var foreground = (Brush)Application.Current.FindResource("TextFillColorPrimaryBrush");
            var border = (Brush)Application.Current.FindResource("SurfaceStrokeColorDefaultBrush");
            var watch = Stopwatch.StartNew();
            var menu = (MenuItem)typeof(FilesContextMenuWrapper).GetMethod("CreateOpenWithMenuItem", Hidden)!.Invoke(null,
                new object?[] { new[] { path }, background, border, foreground, owner, null, context })!;
            watch.Stop();
            Console.WriteLine($"Open With {extension}: construction {watch.ElapsedMilliseconds} ms; {expected.Length} registered handlers");
            assert(menu.Items.Count == 1, "Root menu must defer enumeration and retain the chooser");
            context.Items.Add(menu); context.IsOpen = true; Pump();
            // Close before enumeration's UI continuation; late results must not repopulate.
            menu.IsSubmenuOpen = true; menu.IsSubmenuOpen = false;
            Pump();
            assert(menu.Items.Count == 1, "Closing must remove loading/candidate items");
            var emptiedDuringLoad = false;
            System.Collections.Specialized.NotifyCollectionChangedEventHandler observeItems = (_, _) =>
            {
                if (menu.Items.Count == 0) emptiedDuringLoad = true;
            };
            ((System.Collections.Specialized.INotifyCollectionChanged)menu.Items).CollectionChanged += observeItems;
            menu.IsSubmenuOpen = true;
            Wait(() => menu.Items.OfType<MenuItem>().Any(i => i.Items.Count > 0) || menu.Items.Count == expected.Length + 2 ||
                (expected.Length == 0 && menu.Items.Count == 1 && menu.Items.OfType<MenuItem>().All(i => i.IsEnabled)));
            ((System.Collections.Specialized.INotifyCollectionChanged)menu.Items).CollectionChanged -= observeItems;
            assert(!emptiedDuringLoad, "Loading candidates must never empty the open submenu and close its popup");
            assert(menu.IsSubmenuOpen, "Open With submenu must stay open after loading candidates");
            var all = menu.Items.OfType<MenuItem>().SelectMany(i => i.Items.Count > 0 ? i.Items.OfType<MenuItem>() : i.Icon is Wpf.Ui.Controls.ImageIcon ? new[] { i } : Array.Empty<MenuItem>()).ToArray();
            assert(all.Select(i => i.Header!.ToString()!).Order().SequenceEqual(expected.Order()), "Menu must retain every distinct handler, including equal display names");
            assert(all.All(i => i.Icon is Wpf.Ui.Controls.ImageIcon { Source: not null, Width: 16, Height: 16 }), "Every handler must have a cached icon");
            assert(menu.Foreground == foreground && all.All(i => i.Foreground == foreground), "Theme foreground must remain intact");
            var others = menu.Items.OfType<MenuItem>().FirstOrDefault(i => i.Items.Count > 0);
            if (others != null)
            {
                var count = menu.Items.Count;
                others.IsSubmenuOpen = true; Pump();
                assert(menu.Items.Count == count, "Nested submenu events must not reload the root");
                others.IsSubmenuOpen = false;
            }
            if (all.Length > 0)
            {
                string? invokedPath = null, invokedName = null;
                ApartmentState apartment = ApartmentState.Unknown;
                var hook = service.GetProperty("InvocationOverride", Hidden)!;
                var previous = hook.GetValue(null);
                hook.SetValue(null, (Action<Vanara.PInvoke.Shell32.IAssocHandler, System.Runtime.InteropServices.ComTypes.IDataObject>)((handler, data) =>
                {
                    handler.GetUIName(out invokedName);
                    apartment = Thread.CurrentThread.GetApartmentState();
                    var format = new FORMATETC { cfFormat = 15 /* CF_HDROP */, dwAspect = DVASPECT.DVASPECT_CONTENT, lindex = -1, tymed = TYMED.TYMED_HGLOBAL };
                    data.GetData(ref format, out var medium);
                    try
                    {
                        var name = new System.Text.StringBuilder(32768);
                        DragQueryFile(medium.unionmember, 0, name, (uint)name.Capacity);
                        invokedPath = name.ToString();
                    }
                    finally { ReleaseStgMedium(ref medium); }
                }));
                try
                {
                    // Nativeデータ作成の失敗は先に同期的に検出する。
                    // UIクリックのエラーダイアログでテストが待ち続けることを防ぐ。
                    var preflightTask = (Task)load.Invoke(null, new object[] { path, CancellationToken.None, false })!;
                    preflightTask.GetAwaiter().GetResult();
                    var preflight = preflightTask.GetType().GetProperty("Result")!.GetValue(preflightTask)!;
                    try
                    {
                        var entries = ((System.Collections.IEnumerable)service.GetProperty("Candidates", Hidden)!.GetValue(preflight)!).Cast<object>();
                        foreach (var candidate in entries)
                        {
                            var id = (int)candidate.GetType().GetProperty("Id")!.GetValue(candidate)!;
                            var label = (string)candidate.GetType().GetProperty("DisplayName")!.GetValue(candidate)!;
                            var invoke = (Task)service.GetMethod("InvokeAsync", Hidden)!.Invoke(preflight, new object[] { id, path })!;
                            invoke.GetAwaiter().GetResult();
                            assert(invokedPath == path, "Native selection data object must contain the selected file");
                            assert(invokedName == label, "Each handler identity must map to its original COM handler");
                            assert(apartment == ApartmentState.STA, "Every handler must execute on the owning STA");
                        }
                    }
                    finally { ((IAsyncDisposable)preflight).DisposeAsync().AsTask().GetAwaiter().GetResult(); }
                    invokedPath = null; invokedName = null;
                    var selected = all[0];
                    var peer = new MenuItemAutomationPeer(selected);
                    ((IInvokeProvider)peer.GetPattern(PatternInterface.Invoke)!).Invoke();
                    Wait(() => invokedPath != null);
                    assert(invokedPath == path, "Shell data object must retain spaces and Japanese characters in the selected path");
                    assert(invokedName == selected.Header!.ToString(), "Click must use the exact selected association handler");
                    assert(apartment == ApartmentState.STA, "Invocation must stay on the owning STA");
                }
                finally { hook.SetValue(null, previous); }
            }
            context.IsOpen = false; Pump();
            assert(menu.Items.Count == 1, "Context close must release and reset the session");
        }
        using var canceled = new CancellationTokenSource(); canceled.Cancel();
        var canceledTask = (Task)load.Invoke(null, new object[] { "fixture.txt", canceled.Token, false })!;
        try { canceledTask.GetAwaiter().GetResult(); assert(false, "Canceled load must not enumerate"); }
        catch (OperationCanceledException) { assert(true, "Canceled enumeration observed"); }
    }
}
