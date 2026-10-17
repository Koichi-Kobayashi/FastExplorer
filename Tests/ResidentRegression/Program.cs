using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Json;
using FastExplorer.Services;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        if (args is ["--client", var target, var payload])
        {
            var watch = Stopwatch.StartNew();
            bool accepted = ResidentActivation.TryForwardAsync([Encoding.UTF8.GetString(Convert.FromBase64String(payload))], [int.Parse(target)]).GetAwaiter().GetResult();
            bool wpfLoaded = AppDomain.CurrentDomain.GetAssemblies().Any(assembly => assembly.GetName().Name == "PresentationFramework");
            Console.WriteLine(JsonSerializer.Serialize(new { accepted, milliseconds = watch.ElapsedMilliseconds, wpfLoaded }));
            return accepted ? 0 : 5;
        }
        return RunUi();
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static int RunUi() => UiChecks.Run();
}
