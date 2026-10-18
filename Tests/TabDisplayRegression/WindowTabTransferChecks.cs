using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using ComData = System.Runtime.InteropServices.ComTypes.IDataObject;
using System.Runtime.InteropServices.ComTypes;

internal static partial class Program
{
    private static void CheckTransferChild(string encoded)
    {
        Console.OutputEncoding = Encoding.UTF8;
        var text = Encoding.UTF8.GetString(Convert.FromBase64String(encoded));
        var data = new DataObject();
        data.SetData(TabDragData.TransferFormat, "transfer", false);
        data.SetData(DataFormats.UnicodeText, text);
        var payload = TabDragData.ReadTransfer(data) ?? throw new Exception("The child could not read portable tab data.");
        if (payload.ProcessId == Environment.ProcessId || !TabDragData.Acknowledge(payload))
            throw new Exception("The child could not acknowledge the source process.");
        Console.WriteLine(payload.Path);
    }

    private static void CheckWindowTabTransfer(string root, WindowSettingsService service)
    {
        var tab = Tab("Transfer", service);
        string path = Path.Combine(root, "日本語 と space");
        SetField(tab.ViewModel, "_currentPath", path);
        tab.CurrentPath = path;
        tab.ViewModel.ViewMode = ViewMode.List;
        using (var drag = new TabDragData(tab, PaneTabDrop.Format, SideTabStrip.DragFormat))
        {
            Assert(ReferenceEquals(TabDragData.GetData(drag.Data, PaneTabDrop.Format), tab), "Local drags resolve the original tab through its token.");
            Assert(drag.Data.GetFormats(false).All(format => drag.Data.GetData(format, false) is string), "OLE data must contain only strings, never TabItem or ViewModel objects.");
            Assert(!drag.WasTransferred, "A new or canceled drag has no acknowledgement.");
            var payload = TabDragData.ReadTransfer(drag.Data)!;
            Assert(payload.Path == path && payload.ViewMode == ViewMode.List && payload.CanMove, "Portable data retains the selected path and display mode.");
            foreach (var format in drag.Data.GetFormats(false))
            {
                var request = new FORMATETC { cfFormat = unchecked((short)DataFormats.GetDataFormat(format).Id), dwAspect = DVASPECT.DVASPECT_CONTENT, lindex = -1, tymed = TYMED.TYMED_HGLOBAL };
                ((ComData)drag.Data).GetData(ref request, out var medium);
                try { Assert(medium.tymed == TYMED.TYMED_HGLOBAL, "Every exported tab format supports the OLE HGLOBAL transport without DV_E_TYMED."); }
                finally { ReleaseStgMedium(ref medium); }
            }
            var nativeReader = new DataObject(new NativeTabData((ComData)drag.Data));
            Assert(TabDragData.ReadTransfer(nativeReader)?.Path == path, "The COM-only receiver decodes portable data through OLE, not the local object store.");
            var info = new ProcessStartInfo(Environment.ProcessPath!)
            {
                UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden,
                RedirectStandardOutput = true, RedirectStandardError = true
            };
            info.ArgumentList.Add("--tab-transfer-child");
            info.ArgumentList.Add(Convert.ToBase64String(Encoding.UTF8.GetBytes((string)drag.Data.GetData(DataFormats.UnicodeText)!)));
            using var child = Process.Start(info)!;
            Assert(child.WaitForExit(15000), "The transfer child must finish promptly.");
            Assert(child.ExitCode == 0, "A separate process must read and acknowledge the transfer: " + child.StandardError.ReadToEnd());
            Assert(child.StandardOutput.ReadToEnd().Trim() == path && drag.WasTransferred, "Unicode paths and the receiver acknowledgement cross process boundaries.");
        }

        var ended = new TabDragData(tab, PaneTabDrop.Format);
        var endedData = ended.Data;
        ended.Dispose();
        Assert(TabDragData.GetData(endedData, PaneTabDrop.Format) == null, "Completed drags release references to tab and ViewModel objects.");
        Assert(TabDragData.GetData(new MissingTabData(), PaneTabDrop.Format) == null, "Absent OLE formats must not call GetData and raise DV_E_TYMED.");
        var malformed = new DataObject();
        malformed.SetData(TabDragData.TransferFormat, "transfer", false);
        malformed.SetData(DataFormats.UnicodeText, "{invalid}");
        Assert(TabDragData.ReadTransfer(malformed) == null, "Malformed foreign tab data is rejected.");

        var source = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        source.Tabs.Add(tab); source.SelectedTab = tab;
        ProcessStartInfo? launched = null;
        source.NewWindowLauncherOverride = value => launched = value;
        foreach (string selectedPath in new[] { path, @"C:\", "shell:RecycleBinFolder", "tag:work", "" })
        {
            SetField(tab.ViewModel, "_currentPath", selectedPath);
            source.DuplicateTabToNewWindowCommand.Execute(tab);
            Assert(launched!.ArgumentList[0] == "--single-tab" && launched.ArgumentList.Count == (selectedPath.Length == 0 ? 1 : 2), "Duplicate always requests a single tab, including Home and virtual folders.");
            Assert(selectedPath.Length == 0 || launched.ArgumentList[1] == selectedPath, "Duplicate preserves path arguments without existence checks or quoting loss.");
            Assert(source.Tabs.Single() == tab, "Duplicate does not remove the source tab.");
        }

        // Exercise the actual receiver route for Top and Side headers without a desktop drag.
        foreach (bool sideMode in new[] { false, true })
        {
            service.SetTabDisplayMode(sideMode ? TabDisplayMode.Side : TabDisplayMode.Top);
            var destination = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
            var anchor = Tab("Destination", service); anchor.CurrentPath = ""; anchor.ViewModel.IsHomePage = false;
            destination.Tabs.Add(anchor); destination.SelectedTab = anchor;
            var page = new ExplorerPage(destination);
            SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1100, Height = 650, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            using var drag = new TabDragData(tab, PaneTabDrop.Format);
            var transfer = TabDragData.ReadTransfer(drag.Data)!;
            transfer.ProcessId = Environment.ProcessId + 100000; // Model a different source process in the routed event.
            transfer.Path = ""; // Home needs no real file operations or database writes.
            drag.Data.SetData(DataFormats.UnicodeText, JsonSerializer.Serialize(transfer));
            try
            {
                window.Show(); Pump();
                var owner = Descendants<TabControl>(page).First(control => ReferenceEquals(control.ItemsSource, destination.Tabs));
                FrameworkElement surface = sideMode ? (FrameworkElement)Descendants<SideTabStrip>(page).First(strip => strip.IsVisible && ReferenceEquals(strip.Owner, owner)).FindName("TabList") : owner;
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                var e = (DragEventArgs)constructor.Invoke([drag.Data, DragDropKeyStates.None, DragDropEffects.Move, surface, new Point(20, 15)]);
                e.RoutedEvent = UIElement.PreviewDragOverEvent;
                e.Source = surface;
                Invoke(page, "TabControl_DragOver", owner, e);
                Assert(e.Effects == DragDropEffects.Move && !drag.WasTransferred, "A foreign tab header preflight must not commit or acknowledge.");
                transfer.CanMove = false;
                drag.Data.SetData(DataFormats.UnicodeText, JsonSerializer.Serialize(transfer));
                Invoke(page, "TabControl_DragOver", owner, e);
                Assert(e.Effects == DragDropEffects.None && destination.Tabs.Count == 1 && !drag.WasTransferred, "Locked source tabs must not move between windows.");
                transfer.CanMove = true;
                string originalToken = transfer.Token;
                transfer.Token = Guid.NewGuid().ToString("N");
                drag.Data.SetData(DataFormats.UnicodeText, JsonSerializer.Serialize(transfer));
                e.RoutedEvent = UIElement.PreviewDropEvent;
                Invoke(page, "TabControl_Drop", owner, e); Pump();
                Assert(e.Effects == DragDropEffects.None && destination.Tabs.Count == 1 && source.Tabs.Contains(tab), "An unavailable source acknowledgement must roll back the import and retain the original tab.");
                transfer.Token = originalToken;
                drag.Data.SetData(DataFormats.UnicodeText, JsonSerializer.Serialize(transfer));
                Invoke(page, "TabControl_Drop", owner, e); Pump();
                Assert(e.Effects == DragDropEffects.Move && drag.WasTransferred && destination.Tabs.Count == 2, "Foreign Top/Side drops create the destination before acknowledging.");
                var imported = destination.SelectedTab!; Models.Add(imported.ViewModel);
                Assert(imported != tab && imported.ViewModel.ViewMode == ViewMode.List, "The receiver creates its own ViewModel and preserves display mode.");
            }
            finally { window.Content = null; window.Close(); }
        }
        source.CompleteTabTransfer(tab);
        Assert(!source.Tabs.Contains(tab) && source.Tabs.Count == 1 && source.SelectedTab != tab, "Confirmed transfer of the last tab leaves a usable Home tab.");
        Models.Add(source.SelectedTab!.ViewModel);
    }

    private sealed class MissingTabData : System.Windows.IDataObject
    {
        public object GetData(string format, bool autoConvert) => throw new COMException("tymed", unchecked((int)0x80040069));
        public object GetData(string format) => GetData(format, false);
        public object GetData(Type format) => GetData(format.FullName!, false);
        public bool GetDataPresent(string format, bool autoConvert) => false;
        public bool GetDataPresent(string format) => false;
        public bool GetDataPresent(Type format) => false;
        public string[] GetFormats(bool autoConvert) => [];
        public string[] GetFormats() => [];
        public void SetData(string format, object data, bool autoConvert) => throw new NotSupportedException();
        public void SetData(string format, object data) => throw new NotSupportedException();
        public void SetData(Type format, object data) => throw new NotSupportedException();
        public void SetData(object data) => throw new NotSupportedException();
    }

    private sealed class NativeTabData(ComData inner) : ComData
    {
        public void GetData(ref FORMATETC format, out STGMEDIUM medium) => inner.GetData(ref format, out medium);
        public void GetDataHere(ref FORMATETC format, ref STGMEDIUM medium) => inner.GetDataHere(ref format, ref medium);
        public int QueryGetData(ref FORMATETC format) => inner.QueryGetData(ref format);
        public int GetCanonicalFormatEtc(ref FORMATETC input, out FORMATETC output) => inner.GetCanonicalFormatEtc(ref input, out output);
        public void SetData(ref FORMATETC format, ref STGMEDIUM medium, bool release) => inner.SetData(ref format, ref medium, release);
        public IEnumFORMATETC EnumFormatEtc(DATADIR direction) => inner.EnumFormatEtc(direction);
        public int DAdvise(ref FORMATETC format, ADVF flags, IAdviseSink sink, out int connection) => inner.DAdvise(ref format, flags, sink, out connection);
        public void DUnadvise(int connection) => inner.DUnadvise(connection);
        public int EnumDAdvise(out IEnumSTATDATA? values) => inner.EnumDAdvise(out values);
    }

    [DllImport("ole32.dll")]
    private static extern void ReleaseStgMedium(ref STGMEDIUM medium);
}
