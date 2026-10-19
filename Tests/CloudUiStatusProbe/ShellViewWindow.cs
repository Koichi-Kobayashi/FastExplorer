using System.Runtime.InteropServices;

// Independent native Shell view. No settings persistence, file activation or custom drawing.
internal sealed class ShellViewWindow : System.Windows.Forms.Form
{
    [StructLayout(LayoutKind.Sequential)] private struct Rect { public int Left, Top, Right, Bottom; }
    [StructLayout(LayoutKind.Sequential)] private struct FolderSettings { public uint ViewMode, Flags; }
    [StructLayout(LayoutKind.Sequential)] private struct Key { public Guid Id; public uint Pid; }
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] private struct ColumnInfo
    {
        public uint Size, Mask, State, Width, DefaultWidth, IdealWidth;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)] public string Name;
    }
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Initialize(IntPtr self, IntPtr parent, ref Rect rect, ref FolderSettings settings);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Simple(IntPtr self);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int SetOptions(IntPtr self, uint options);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Browse(IntPtr self, IntPtr pidl, uint flags);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int View(IntPtr self, ref Guid iid, out IntPtr view);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int SetRect(IntPtr self, IntPtr defer, Rect rect);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Columns(IntPtr self, [In] Key[] keys, uint count);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Column(IntPtr self, ref Key key, ref ColumnInfo info);
    [DllImport("ole32.dll")] private static extern int CoCreateInstance(ref Guid clsid, IntPtr outer, uint context, ref Guid iid, out IntPtr obj);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHParseDisplayName(string path, IntPtr context, out IntPtr pidl, uint mask, out uint attributes);
    private static T Method<T>(IntPtr obj, int slot) where T : Delegate => Marshal.GetDelegateForFunctionPointer<T>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(obj), slot * IntPtr.Size));
    private readonly System.Windows.Forms.Panel _host = new() { Dock = System.Windows.Forms.DockStyle.Fill };
    private readonly System.Windows.Forms.Timer _configure = new() { Interval = 250 };
    private readonly System.Windows.Forms.Timer _close = new() { Interval = 90000 };
    private IntPtr _browser;
    private bool _initialized;
    private int _attempts;
    private readonly string[] _samples;
    private readonly string _folder;
    private ShellViewWindow(string folder, string[] samples)
    {
        _samples = samples;
        _folder = folder;
        Text = "Independent Shell UIStatus Probe — no view-state persistence";
        Width = 1040; Height = 740;
        var note = new System.Windows.Forms.Label { Dock = System.Windows.Forms.DockStyle.Top, Height = 40,
            Text = "Observation only. Do not open or edit items. Auto-closes after 90 seconds.\r\n" + folder };
        Controls.Add(_host); Controls.Add(note);
        Shown += (_, _) =>
        {
            try
            {
                var clsid = new Guid("71F96385-DDD6-48D3-A0C1-AE06E8B055FB");
                var iid = new Guid("DFD3B6B5-C10C-4BE9-85F6-A66969F402F6");
                Check("CoCreateInstance.IExplorerBrowser", CoCreateInstance(ref clsid, IntPtr.Zero, 1, ref iid, out _browser));
                Check("SetOptions.NOPERSISTVIEWSTATE.NOTRAVELLOG.NOBORDER", Method<SetOptions>(_browser, 11)(_browser, 0xC8));
                var rect = BoundsForHost(); var settings = new FolderSettings { ViewMode = 4, Flags = 0 };
                Check("Initialize", Method<Initialize>(_browser, 3)(_browser, _host.Handle, ref rect, ref settings)); _initialized = true;
                IntPtr pidl = IntPtr.Zero;
                try { Check("SHParseDisplayName", SHParseDisplayName(folder, IntPtr.Zero, out pidl, 0, out _)); Check("BrowseToIDList", Method<Browse>(_browser, 13)(_browser, pidl, 0)); }
                finally { if (pidl != IntPtr.Zero) Marshal.FreeCoTaskMem(pidl); }
                _configure.Start(); _close.Start();
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); Close(); }
        };
        _host.SizeChanged += (_, _) => { if (_initialized) Method<SetRect>(_browser, 5)(_browser, IntPtr.Zero, BoundsForHost()); };
        _configure.Tick += (_, _) => Configure();
        _close.Tick += (_, _) => Close();
        FormClosed += (_, _) =>
        {
            _configure.Dispose(); _close.Dispose();
            if (_initialized) Method<Simple>(_browser, 4)(_browser);
            if (_browser != IntPtr.Zero) Marshal.Release(_browser);
            _browser = IntPtr.Zero;
        };
    }
    private Rect BoundsForHost() => new() { Right = _host.ClientSize.Width, Bottom = _host.ClientSize.Height };
    private static void Check(string name, int hr) { Console.WriteLine($"{name}: 0x{unchecked((uint)hr):X8}"); Marshal.ThrowExceptionForHR(hr); }
    private void Configure()
    {
        IntPtr view = IntPtr.Zero, manager = IntPtr.Zero;
        try
        {
            var iid = new Guid("000214E3-0000-0000-C000-000000000046");
            int hr = Method<View>(_browser, 17)(_browser, ref iid, out view);
            if (hr < 0) { if (++_attempts > 40) { Console.WriteLine("GetCurrentView timeout"); _configure.Stop(); } return; }
            Check("GetCurrentView.IShellView", hr); _configure.Stop();
            foreach (var (name, text) in new[] { ("IShellView2", "88E39E80-3578-11CF-AE69-08002B2E1262"), ("IShellView3", "EC39FA88-F8AF-41C5-8421-38BED28F4673"), ("IFolderView2", "1AF3A467-214F-4298-908E-06B03E0B39F9") })
            { iid = new(text); hr = Marshal.QueryInterface(view, in iid, out var result); Console.WriteLine($"QueryInterface.{name}: 0x{unchecked((uint)hr):X8}"); if (result != IntPtr.Zero) Marshal.Release(result); }
            iid = new("D8EC27BB-3F3B-4042-B10A-4ACFD924D453"); Check("QueryInterface.IColumnManager", Marshal.QueryInterface(view, in iid, out manager));
            Key[] columns = [new() { Id = new("B725F130-47EF-101A-A5F1-02608C9EEBAC"), Pid = 10 },
                new() { Id = new("E77E90DF-6271-4F5B-834F-2DD1F245DDA4"), Pid = 2 },
                new() { Id = new("B725F130-47EF-101A-A5F1-02608C9EEBAC"), Pid = 12 }];
            Check("IColumnManager.SetColumns.Name.UIStatus.Size", Method<Columns>(manager, 7)(manager, columns, (uint)columns.Length));
            for (int i = 0; i < columns.Length; i++)
            { var info = new ColumnInfo { Size = (uint)Marshal.SizeOf<ColumnInfo>(), Mask = 1, Width = i == 0 ? 360u : 110u, Name = "" }; Check("SetColumnInfo.Width", Method<Column>(manager, 3)(manager, ref columns[i], ref info)); }
            Program.InspectViewContext(view, _folder, _samples);
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); _configure.Stop(); }
        finally { if (manager != IntPtr.Zero) Marshal.Release(manager); if (view != IntPtr.Zero) Marshal.Release(view); }
    }
    internal static void Run(string folder, string[] samples)
    {
        if (!System.IO.Path.IsPathFullyQualified(folder)) throw new ArgumentException("Absolute folder path required");
        System.Windows.Forms.Application.EnableVisualStyles();
        using var window = new ShellViewWindow(folder, samples); System.Windows.Forms.Application.Run(window);
    }
}
