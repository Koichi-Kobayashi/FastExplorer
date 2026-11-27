using System.IO;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Interop;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static int checks;
    private static void Check(bool condition, string message)
    { if (!condition) throw new InvalidOperationException(message); checks++; Console.WriteLine("PASS " + message); }
    private static void Pump(Func<bool> done)
    {
        var timeout = DateTime.UtcNow.AddSeconds(12);
        while (!done() && DateTime.UtcNow < timeout)
        {
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame);
            Thread.Sleep(10);
        }
        if (!done()) throw new TimeoutException("Clipboard notification timed out");
    }
    private static DataObject Data(string[] paths, uint? effect = 2, bool legacy = false)
    {
        var data = new DataObject(); data.SetData(DataFormats.FileDrop, paths);
        if (effect.HasValue) data.SetData(CutClipboardState.DropEffectFormat, new MemoryStream(BitConverter.GetBytes(effect.Value)));
        if (legacy) data.SetData(CutClipboardState.CutFormat, true);
        return data;
    }

    private static void WriteClipboard(Action write)
    {
        for (int attempt = 0; ; attempt++)
        {
            try { write(); return; }
            catch (COMException) when (attempt < 20) { Thread.Sleep(50); }
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        string root = Path.Combine(Path.GetTempPath(), "FastExplorer-cut-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        string a = Path.Combine(root, "a.txt"), b = Path.Combine(root, "b.txt"), folder = Path.Combine(root, "folder");
        File.WriteAllText(a, "cut test"); File.WriteAllText(b, "other"); Directory.CreateDirectory(folder);
        try
        {
            Check(CutClipboardState.ReadPaths(Data([a, b, folder])).Length == 3, "Shell move includes multiple files and folders");
            Check(CutClipboardState.ReadPaths(Data([a], null, true)).Length == 1, "Legacy FastExplorer cut format");
            Check(CutClipboardState.ReadPaths(Data([a], 1, true)).Length == 0, "Explicit Shell copy overrides legacy marker");
            Check(CutClipboardState.ReadPaths(new DataObject(DataFormats.Text, "external")).Length == 0, "External text clears state");
            var state = CutClipboardState.Current;
            state.Apply(1, [a, b, folder]);
            Check(state.Contains(Path.Combine(root, ".", "A.TXT")), "Normalized full path and case");
            Check(!state.Contains(Path.Combine(root, "other", "a.txt")), "Same name in another folder is unaffected");
            var item = new FileSystemItem { FullPath = a, Name = "a.txt" };
            TextBlock View(bool icon = false)
            {
                var view = new TextBlock { DataContext = item };
                BindingOperations.SetBinding(view, UIElement.OpacityProperty,
                    (BindingBase)new CutOpacityExtension { Icon = icon }.ProvideValue(null!));
                return view;
            }
            var left = View(); var right = View(); var tab = View(); var icon = View(true);
            Check(left.Opacity == .55 && right.Opacity == .55 && tab.Opacity == .55 && icon.Opacity == .55, "Shared bindings for tabs and split panes");
            state.Apply(2, [b]);
            Check(left.Opacity == 1 && right.Opacity == 1, "New cut resets all previous views");
            item.FullPath = b;
            Check(left.Opacity == .55, "Recycled row follows new path");
            item.ApplyRename(Path.Combine(root, "renamed.txt"), 1);
            Check(left.Opacity == 1, "Rename follows clipboard path without guessing identity");
            state.Apply(3, []);
            Check(!state.Contains(b), "Copy clears cut snapshot");

            uint current = CutClipboardState.GetSequence();
            state.Apply(current, [a, b, folder]);
            foreach (var status in Enum.GetValues<TransferStatus>())
            {
                var result = new FileTransferContext();
                result.Plan(b, root, TransferKind.Move).Status = status;
                state.Complete(current, result);
                Check(state.Contains(b) == (status != TransferStatus.Success), "Move result " + status);
                // A new clipboard sequence is normally needed to select a completed source again.
                state.Apply(current + 1, []); state.Apply(current, [a, b, folder]);
            }
            var copy = new FileTransferContext();
            copy.Plan(a, root, TransferKind.Copy).Status = TransferStatus.Success;
            state.Complete(current, copy);
            Check(state.Contains(a), "Cross-drive copy retains existing cut semantics");
            var revision = state.Revision;
            state.Apply(current, [a, b, folder]);
            Check(state.Revision == revision, "Identical snapshots avoid redundant binding updates");
            var hidden = new FileSystemItem { FullPath = a, Attributes = FileAttributes.Hidden };
            icon.DataContext = hidden;
            Check(icon.Opacity == .5, "Hidden cut icon preserves existing 0.5 opacity without multiplication");
            var inserted = View(); inserted.DataContext = new FileSystemItem { FullPath = a };
            Check(inserted.Opacity == .55, "Newly loaded items immediately use the shared snapshot");
            int itemChanges = 0;
            item.PropertyChanged += (_, _) => itemChanges++;
            state.Apply(current + 1, []);
            Check(itemChanges == 0 && inserted.Opacity == 1, "Clipboard display updates do not invalidate file metadata or Shell icons");
            var xaml = XDocument.Load(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/Views/Pages/ExplorerPage.xaml"));
            var opacity = xaml.Descendants().Where(e => e.Attribute("Opacity")?.Value.Contains("CutOpacity") == true).ToArray();
            Check(opacity.Length > 15 && opacity.All(e => e.Name.LocalName is "ShellIconImage" or "TextBlock" or "TextBox"),
                "Production templates apply cut opacity only to icons and names, never selection rows or other columns");
            CheckLocalizedTransferErrors();
            if (args.Contains("--no-clipboard"))
            {
                Console.WriteLine($"PASS {checks} deterministic checks; live clipboard checks explicitly excluded");
                return 0;
            }

            // Real Win32 notification and asynchronous OLE reads; no production window required.
            using var source = new HwndSource(new HwndSourceParameters("Cut regression") { Width = 1, Height = 1 });
            state.Attach(source);
            WriteClipboard(() => Clipboard.SetDataObject(Data([a, b, folder]), true));
            Pump(() => state.Contains(a) && state.Contains(folder));
            Check(true, "WM_CLIPBOARDUPDATE observes external Shell cut");
            var sequence = CutClipboardState.GetSequence();
            var operation = new FileTransferContext();
            operation.Plan(a, Path.Combine(root, "moved.txt"), TransferKind.Move).Status = TransferStatus.Success;
            operation.Plan(b, root, TransferKind.Move).Status = TransferStatus.Failed;
            operation.Plan(folder, root, TransferKind.Move).Status = TransferStatus.Skipped;
            state.Complete(sequence, operation);
            Check(!state.Contains(a) && state.Contains(b) && state.Contains(folder), "Only confirmed successful moves clear; failure and skip remain");
            state.Apply(sequence, [a, b, folder]);
            Check(!state.Contains(a), "Unchanged clipboard does not resurrect completed move");
            var cancelled = new FileTransferContext();
            cancelled.Plan(b, root, TransferKind.Move).Status = TransferStatus.Cancelled;
            cancelled.Plan(folder, root, TransferKind.Move).Status = TransferStatus.PartialSuccess;
            state.Complete(sequence, cancelled);
            Check(state.Contains(b) && state.Contains(folder), "Cancel and partial folder move retain state");
            WriteClipboard(() => Clipboard.SetDataObject(Data([a]), true));
            Pump(() => state.Contains(a) && !state.Contains(b));
            state.Complete(sequence, operation);
            Check(state.Contains(a), "Old asynchronous transfer cannot clear a newer cut");
            WriteClipboard(() => Clipboard.SetText("external clipboard replacement"));
            Pump(() => !state.Contains(a));
            Check(true, "External clipboard replacement restores opacity");
            Check(left.Opacity == 1 && right.Opacity == 1, "Noncut views stay opaque after notifications");
            var crossDriveRoot = args.SkipWhile(arg => arg != "--cross-drive-root").Skip(1).FirstOrDefault();
            CheckFolderPaste(root, crossDriveRoot);
            Console.WriteLine($"PASS {checks} checks");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
        finally { CutClipboardState.Current.Dispose(); Directory.Delete(root, true); app.Shutdown(); }
    }
}
