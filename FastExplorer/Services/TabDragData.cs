using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows;
using FastExplorer.Models;

namespace FastExplorer.Services;

/// <summary>OLEへは文字列だけを渡し、UI・ViewModelのオブジェクトをプロセス外へ公開しない。</summary>
internal sealed class TabDragData : IDisposable
{
    internal const string TransferFormat = "FastExplorer.TabTransfer.v1";
    private static readonly Dictionary<string, object> LocalObjects = new();
    private readonly string _token = Guid.NewGuid().ToString("N");
    private readonly EventWaitHandle? _received;
    internal DataObject Data { get; } = new();
    internal bool WasTransferred => _received?.WaitOne(0) == true;

    internal TabDragData(object item, params string[] formats)
    {
        LocalObjects.Add(_token, item);
        foreach (var format in formats) Data.SetData(format, _token, false);
        if (item is not ExplorerTab tab) return;
        _received = new EventWaitHandle(false, EventResetMode.ManualReset, EventName(_token));
        var payload = new TabTransfer
        {
            Token = _token, ProcessId = Environment.ProcessId,
            Path = tab.ViewModel?.CurrentPath ?? tab.CurrentPath,
            CanMove = tab.CanClose, ViewMode = tab.ViewModel?.ViewMode ?? ViewMode.Details
        };
        Data.SetData(TransferFormat, _token, false);
        Data.SetData(DataFormats.UnicodeText, JsonSerializer.Serialize(payload));
    }

    internal static object? GetData(IDataObject data, string format)
    {
        try
        {
            if (!data.GetDataPresent(format, false)) return null;
            var value = data.GetData(format, false);
            if (value is string token) return LocalObjects.GetValueOrDefault(token);
            // 同一プロセスの既存の呼び出し・テストとの互換性。新しいドラッグでは使用しない。
            return value is ExplorerTab or Wpf.Ui.Controls.TabGroup ? value : null;
        }
        catch (Exception ex) when (ex is COMException or System.Runtime.Serialization.SerializationException or NotSupportedException)
        { return null; }
    }

    internal static TabTransfer? ReadTransfer(IDataObject data)
    {
        try
        {
            if (!data.GetDataPresent(TransferFormat, false) || !data.GetDataPresent(DataFormats.UnicodeText, false)) return null;
            if (data.GetData(DataFormats.UnicodeText, false) is not string text || text.Length > 65536) return null;
            var value = JsonSerializer.Deserialize<TabTransfer>(text);
            return value?.Version == 1 && Guid.TryParseExact(value.Token, "N", out _) &&
                value.ProcessId > 0 && value.Path != null && value.Path.Length <= 32768 &&
                !value.Path.Contains('\0') && Enum.IsDefined(value.ViewMode)
                ? value : null;
        }
        catch (Exception ex) when (ex is COMException or JsonException or NotSupportedException)
        { return null; }
    }

    internal static bool Acknowledge(TabTransfer transfer)
    {
        try
        {
            using var received = EventWaitHandle.OpenExisting(EventName(transfer.Token));
            return received.Set();
        }
        catch (Exception ex) when (ex is WaitHandleCannotBeOpenedException or UnauthorizedAccessException or System.IO.IOException)
        { return false; }
    }

    private static string EventName(string token) => "Local\\FastExplorer.TabTransfer." + token;
    public void Dispose() { LocalObjects.Remove(_token); _received?.Dispose(); }
}

internal sealed class TabTransfer
{
    public int Version { get; set; } = 1;
    public string Token { get; set; } = "";
    public int ProcessId { get; set; }
    public string Path { get; set; } = "";
    public bool CanMove { get; set; }
    public ViewMode ViewMode { get; set; } = ViewMode.Details;
}
