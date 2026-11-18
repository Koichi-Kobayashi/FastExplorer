using System.Runtime.CompilerServices;
using FastExplorer.Services;

namespace FastExplorer;

internal static class Program
{
    [STAThread]
    public static void Main(string[] args)
    {
        // Before resident forwarding, WPF resources, settings, and DI initialization.
        if (args.Length == 3 && args[0] == "--shell-overlay-worker")
        { IsolatedShellOverlay.RunWorker(args[1], args[2]); return; }
        // 常駐先へ渡せた場合は、WPFのリソースやDIを初期化する前に終了する。
        try { if (ResidentActivation.TryForwardAsync(args).GetAwaiter().GetResult()) return; }
        catch { /* 常駐先の検出に失敗しても通常起動できるようにする。 */ }
        RunApplication(args);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void RunApplication(string[] args)
    {
        var app = new App();
        app.PrepareLaunch(args);
        app.InitializeComponent();
        app.Run();
    }
}
