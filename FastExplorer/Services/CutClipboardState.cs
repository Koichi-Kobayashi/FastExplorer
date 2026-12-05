using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;
using IDataObject = System.Windows.IDataObject;

namespace FastExplorer.Services;

// Presentation-only snapshot. Never writes to the clipboard or probes source paths.
public sealed class CutClipboardState : INotifyPropertyChanged, IDisposable
{
    internal const string CutFormat = "FastExplorer.CutOperation";
    internal const string DropEffectFormat = "Preferred DropEffect";
    public static CutClipboardState Current { get; } = new();
    private CutClipboardState() { }
    private HashSet<string> _paths = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _completed = new(StringComparer.OrdinalIgnoreCase);
    private uint _sequence;
    private HwndSource? _source;
    private DispatcherTimer? _timer;
    private Dispatcher? _reader;
    private bool _reading;
    private int _revision;
    public int Revision => _revision;
    internal bool HasCutItems => _paths.Count != 0;
    public event PropertyChangedEventHandler? PropertyChanged;

    internal static string Normalize(string path)
    {
        try { return Path.IsPathFullyQualified(path) ? Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)) : string.Empty; }
        catch (Exception e) when (e is ArgumentException or NotSupportedException or PathTooLongException) { return string.Empty; }
    }

    public bool Contains(string path) => _paths.Contains(Normalize(path));

    internal static bool IsCut(IDataObject data)
    {
        if (data.GetDataPresent(DropEffectFormat))
        {
            var effect = data.GetData(DropEffectFormat);
            byte[]? bytes = effect switch { MemoryStream stream => stream.ToArray(), byte[] array => array, _ => null };
            if (bytes is { Length: >= 4 }) return (BitConverter.ToUInt32(bytes, 0) & 2) != 0;
            // Unknown/truncated shell data is not evidence of a copy operation.
            throw new InvalidDataException("Invalid Preferred DropEffect");
        }
        return data.GetDataPresent(CutFormat);
    }

    internal static string[] ReadPaths(IDataObject? data)
    {
        if (data == null || !data.GetDataPresent(DataFormats.FileDrop) || !IsCut(data)) return [];
        return ReadFileDrop(data);
    }

    internal static string[] ReadFileDrop(IDataObject data)
    {
        // WPF の OLE 読み出しは長い CF_HDROP パスを切り詰める。元の文字数で取得する。
        if (data is System.Runtime.InteropServices.ComTypes.IDataObject native)
        {
            var format = new FORMATETC { cfFormat = 15, dwAspect = DVASPECT.DVASPECT_CONTENT, lindex = -1, tymed = TYMED.TYMED_HGLOBAL };
            if (native.QueryGetData(ref format) == 0)
            {
                native.GetData(ref format, out var medium);
                try
                {
                    if (medium.tymed != TYMED.TYMED_HGLOBAL || medium.unionmember == IntPtr.Zero)
                        throw new InvalidDataException("Invalid CF_HDROP");
                    var paths = new string[DragQueryFile(medium.unionmember, uint.MaxValue, null, 0)];
                    for (uint index = 0; index < paths.Length; index++)
                    {
                        uint length = DragQueryFile(medium.unionmember, index, null, 0);
                        var path = new StringBuilder(checked((int)length + 1));
                        if (length == 0 || DragQueryFile(medium.unionmember, index, path, (uint)path.Capacity) != length)
                            throw new InvalidDataException("Invalid CF_HDROP path");
                        paths[index] = path.ToString();
                    }
                    return paths;
                }
                finally { ReleaseStgMedium(ref medium); }
            }
        }

        if (!data.GetDataPresent(DataFormats.FileDrop)) return [];
        return data.GetData(DataFormats.FileDrop) switch {
            string[] paths => paths,
            System.Collections.Specialized.StringCollection paths => paths.Cast<string>().ToArray(),
            _ => throw new InvalidDataException("Invalid FileDrop")
        };
    }

    internal bool WasMoved(uint sequence, string path) => sequence == _sequence && _completed.Contains(Normalize(path));

    [DllImport("shell32.dll", EntryPoint = "DragQueryFileW", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern uint DragQueryFile(IntPtr drop, uint index, [Out] StringBuilder? file, uint capacity);

    [DllImport("ole32.dll")]
    private static extern void ReleaseStgMedium(ref STGMEDIUM medium);

    internal void Apply(uint sequence, IEnumerable<string> paths)
    {
        if (_sequence != sequence) { _sequence = sequence; _completed.Clear(); }
        var next = paths.Select(Normalize).Where(p => p.Length != 0 && !_completed.Contains(p)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (_paths.SetEquals(next)) return;
        _paths = next;
        _revision++;
        PropertyChanged?.Invoke(this, new(nameof(Revision)));
    }

    internal void Complete(uint sequence, FileTransferContext operation)
    {
        // A later Ctrl+X (even on the same path) belongs to a different operation.
        if (sequence != GetSequence()) return;
        if (sequence != _sequence) Apply(sequence, []);
        foreach (var item in operation.Items)
            if (item.Kind == TransferKind.Move && item.Status == TransferStatus.Success)
                _completed.Add(Normalize(item.SourcePath));
        Apply(sequence, _paths.ToArray());
    }

    internal void Attach(HwndSource source)
    {
        if (_source != null) return;
        _source = source;
        source.AddHook(Hook);
        if (!AddClipboardFormatListener(source.Handle))
            System.Diagnostics.Trace.TraceWarning("Clipboard listener registration failed: " + Marshal.GetLastWin32Error());
        _timer = new DispatcherTimer(TimeSpan.FromMilliseconds(120), DispatcherPriority.Background,
            (_, _) => ReadAsync(), source.Dispatcher);
        var thread = new Thread(() => {
            var reader = Dispatcher.CurrentDispatcher;
            source.Dispatcher.BeginInvoke(new Action(() => {
                if (_source != source) { reader.BeginInvokeShutdown(DispatcherPriority.Background); return; }
                _reader = reader;
                RequestRefresh();
            }));
            Dispatcher.Run();
        }) { IsBackground = true, Name = "Cut clipboard reader" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
    }

    private IntPtr Hook(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
    {
        if (message == 0x031D) RequestRefresh(); // WM_CLIPBOARDUPDATE; leave other listeners intact.
        return IntPtr.Zero;
    }

    internal void RequestRefresh() { _timer?.Stop(); _timer?.Start(); }

    private void ReadAsync()
    {
        if (_reading || _reader == null || _source == null) return;
        _timer!.Stop();
        _reading = true;
        var ui = _source.Dispatcher;
        _reader.BeginInvoke(new Action(() => {
            var sequence = GetSequence();
            string[]? paths = null;
            try { paths = ReadPaths(Clipboard.GetDataObject()); }
            catch (Exception) { /* Busy/delayed-rendering clipboard: retain the last snapshot and retry. */ }
            var stable = sequence == GetSequence();
            ui.BeginInvoke(new Action(() => {
                _reading = false;
                if (_source == null) return;
                if (paths != null && stable && sequence == GetSequence()) Apply(sequence, paths);
                else RequestRefresh(); // Keep the previous snapshot while the clipboard is busy.
            }));
        }));
    }

    public void Dispose()
    {
        _timer?.Stop();
        if (_source != null) { RemoveClipboardFormatListener(_source.Handle); _source.RemoveHook(Hook); _source = null; }
        _reader?.BeginInvokeShutdown(DispatcherPriority.Background);
    }

    [DllImport("user32.dll", EntryPoint = "GetClipboardSequenceNumber")]
    internal static extern uint GetSequence();
    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AddClipboardFormatListener(IntPtr hwnd);
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool RemoveClipboardFormatListener(IntPtr hwnd);
}
