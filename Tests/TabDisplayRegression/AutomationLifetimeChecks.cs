using System.Reflection;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;

internal static partial class Program
{
    private static void CheckAutomationDiagnostics()
    {
#if DEBUG
        var diagnostics = typeof(FastExplorer.Models.ExplorerTab).Assembly.GetType("FastExplorer.Logging.TabAutomationDiagnostics")!;
        const BindingFlags flags = BindingFlags.Static | BindingFlags.NonPublic;
        var directory = Path.GetFullPath(Path.Combine("logs", "automation-lifetime-" + Guid.NewGuid().ToString("N")));
        var previousSwitch = Environment.GetEnvironmentVariable("FASTEXPLORER_TRACE_UI_AUTOMATION");
        try
        {
            Environment.SetEnvironmentVariable("FASTEXPLORER_TRACE_UI_AUTOMATION", "1");
            diagnostics.GetMethod("Start", flags)!.Invoke(null, [directory]);
            CheckAutomationLifetime();
            AutomationShutdownChecks.Run(Assert);
        }
        finally
        {
            diagnostics.GetMethod("Stop", flags)!.Invoke(null, null);
            Environment.SetEnvironmentVariable("FASTEXPLORER_TRACE_UI_AUTOMATION", previousSwitch);
        }
        var log = string.Join("\n", Directory.GetFiles(directory, "*.log").Select(File.ReadAllText));
        Assert(log.Contains("FIRST-CHANCE") && log.Contains("MS.Internal.Automation.ElementProxy.GetPropertyValue") && log.Contains("MS.Internal.Automation.ElementUtil.Invoke"),
            "Debug diagnostic records full stacks for both expired and shutdown UIA requests");
        Assert(log.Contains("dispatcherShutdown=") && log.Contains("Throw-time stack:"), "Diagnostic includes shutdown state and throw-time stack");
        Console.WriteLine("Diagnostic logs: " + directory);
#else
        CheckAutomationLifetime();
        AutomationShutdownChecks.Run(Assert);
#endif
    }

    // Controlled stale-client requests identify WPF's own exception path. They do
    // not establish which external automation client is querying the user's app.
    private static void CheckAutomationLifetime()
    {
        var retired = RetireAutomationElement();
        GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
        Assert(!retired.Peer.IsAlive, "The retired peer has no remaining live UI owner");
        int rejected = 0;
        for (int i = 0; i < 16; i++)
        {
            try { retired.Provider.GetPropertyValue(AutomationElement.NameProperty.Id); }
            catch (ElementNotAvailableException error)
            {
                Assert(error.Source == "PresentationCore" && error.StackTrace!.Contains("MS.Internal.Automation.ElementProxy.GetPropertyValue"),
                    "Expired provider requests originate in WPF's PresentationCore bridge");
                if (i == 0) Console.WriteLine("CONTROLLED EXPIRED UIA PROVIDER (caught by test client):\n" + error);
                rejected++;
            }
        }
        Assert(rejected == 16, "WPF rejects each expired client reference rather than accessing a nonexistent UI");
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static (IRawElementProviderSimple Provider, WeakReference Peer) RetireAutomationElement()
    {
        var button = new Button { Content = "Retired menu action" };
        var window = new Window { Content = button, Width = 300, Height = 180, Left = -10000, Top = -10000,
            ShowActivated = false, ShowInTaskbar = false };
        window.Show(); Pump();
        var peer = UIElementAutomationPeer.CreatePeerForElement(button)!;
        var wrap = typeof(AutomationPeer).GetMethod("ProviderFromPeer", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var provider = (IRawElementProviderSimple)wrap.Invoke(peer, [peer])!;
        Assert(Equals(provider.GetPropertyValue(AutomationElement.NameProperty.Id), "Retired menu action"), "Live automation provider exposes its action name");
        window.Close(); Pump();
        return (provider, new WeakReference(peer));
    }
}
