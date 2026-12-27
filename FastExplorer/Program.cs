using System.IO;
using System.Runtime;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using FastExplorer.Services;

namespace FastExplorer;

internal static class Program
{
    [STAThread]
    public static void Main(string[] args)
    {
        bool newWindow = false;
        if (args.Length > 0 && args[0] == "--fast-launch-v1")
        {
            if (args.Length is not (4 or 5) || args[1] != "WPF" || !Guid.TryParseExact(args[2], "N", out _) ||
                args[3] is not ("Open" or "NewWindow") || (args.Length == 5 && !Path.IsPathFullyQualified(args[4])))
            { Environment.ExitCode = 2; return; }
            newWindow = args[3] == "NewWindow";
            args = args[4..];
        }
        // Before resident forwarding, WPF resources, settings, and DI initialization.
        if (args.Length == 3 && args[0] == "--shell-overlay-worker")
        { IsolatedShellOverlay.RunWorker(args[1], args[2]); return; }
        if (SignInStartup.IsActivation(args))
        {
            StartStartupProfile();
            RunApplication([], true);
            return;
        }
        // 常駐先へ渡せた場合は、WPFのリソースやDIを初期化する前に終了する。
        try { if (!newWindow && ResidentActivation.TryForwardAsync(args).GetAwaiter().GetResult()) return; }
        catch { /* 常駐先の検出に失敗しても通常起動できるようにする。 */ }
        // WPF の初期化と並行して、前回の起動で使ったメソッドをコンパイルする。
        StartStartupProfile();
        RunApplication(args);
    }

    private static void StartStartupProfile()
    {
        if (Environment.ProcessorCount < 2) return;

        try
        {
            var directory = Path.Combine(SharedPersistence.DirectoryPath, "startup");
            Directory.CreateDirectory(directory);
            ProfileOptimization.SetProfileRoot(directory);
            ProfileOptimization.StartProfile($"gui-{RuntimeInformation.ProcessArchitecture}.prof");
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // キャッシュが書き込めない環境でも通常起動を続ける。
        }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void RunApplication(string[] args, bool prewarm = false)
    {
        var app = new App();
        app.WaitingForFirstShow = prewarm;
        app.PrepareLaunch(args);
        app.InitializeComponent();
        app.Run();
    }
}
