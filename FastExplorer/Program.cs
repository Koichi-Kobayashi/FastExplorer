using System.Runtime.CompilerServices;
using FastExplorer.Services;

namespace FastExplorer;

internal static class Program
{
    [STAThread]
    public static void Main(string[] args)
    {
        // 常駐先へ渡せた場合は、WPFのリソースやDIを初期化する前に終了する。
        try { if (ResidentActivation.TryForwardAsync(args).GetAwaiter().GetResult()) return; }
        catch { /* 常駐先の検出に失敗しても通常起動できるようにする。 */ }
        RunApplication();
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void RunApplication()
    {
        var app = new App();
        app.InitializeComponent();
        app.Run();
    }
}
