using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Text;
using FastExplorer.Services;

internal static class OverlayShutdownChecks
{
    internal static void Run(Action<bool, string> check)
    {
        var disposedStacks = new List<string>();
        void Capture(object? sender, FirstChanceExceptionEventArgs args)
        {
            if (args.Exception is ObjectDisposedException)
                lock (disposedStacks) if (disposedStacks.Count < 12) disposedStacks.Add(new StackTrace(1, true).ToString());
        }
        AppDomain.CurrentDomain.FirstChanceException += Capture;
        try
        {
            // Real connected pipes and the production teardown; no Shell or external UIA client is involved.
            string name = "FastExplorer-shutdown-test-" + Guid.NewGuid().ToString("N");
            using var server = new NamedPipeServerStream(name, PipeDirection.InOut, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous);
            using var remote = new NamedPipeClientStream(".", name, PipeDirection.InOut, PipeOptions.Asynchronous);
            var connected = server.WaitForConnectionAsync();
            remote.Connect(3000); connected.GetAwaiter().GetResult();
            var client = new IsolatedShellOverlay.Client();
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            typeof(IsolatedShellOverlay.Client).GetField("_pipe", flags)!.SetValue(client, server);
            typeof(IsolatedShellOverlay.Client).GetField("_reader", flags)!.SetValue(client, new StreamReader(server, Encoding.UTF8, false, 4096, true));
            typeof(IsolatedShellOverlay.Client).GetField("_writer", flags)!.SetValue(client, new StreamWriter(server, new UTF8Encoding(false), 4096, true) { AutoFlush = true });
            client.Dispose(); client.Dispose();
            foreach (string stack in disposedStacks) Console.WriteLine("PIPE FIRST-CHANCE:\n" + stack);
            check(disposedStacks.Count == 0, "normal teardown must dispose stream wrappers while their pipe is still open");
            check(!server.IsConnected, "the pipe must be released after its wrappers");

            int starts = 0;
            using var unused = new IsolatedShellOverlay.Client(_ => { starts++; throw new InvalidOperationException("must not restart"); });
            unused.Dispose(); unused.Dispose();
            check(!unused.Query("after dispose").Success && starts == 0, "a disposed client must not restart a worker");

            Process? child = null;
            using var blocked = new IsolatedShellOverlay.Client(start =>
            {
                start.FileName = Path.ChangeExtension(typeof(OverlayShutdownChecks).Assembly.Location, ".exe");
                string pipe = start.ArgumentList[1], parent = start.ArgumentList[2];
                start.ArgumentList.Clear();
                foreach (string arg in new[] { "--fake-overlay-worker", pipe, parent, "hang" }) start.ArgumentList.Add(arg);
                var owned = Process.Start(start)!;
                child = Process.GetProcessById(owned.Id); _ = child.Handle;
                return owned;
            }, TimeSpan.FromMilliseconds(400));
            check(!blocked.Query("timeout").Success, "a real pending read must time out and return the icon fallback");
            blocked.Dispose(); blocked.Dispose();
            check(child != null && child.WaitForExit(3000), "timeout teardown must reclaim its dedicated child");
            child?.Dispose();
            check(disposedStacks.Count == 0, "timeout teardown must cancel and observe pending reads before releasing the pipe");

            string signal = "Local\\FastExplorer-overlay-read-ready-" + Guid.NewGuid().ToString("N");
            using var ready = new EventWaitHandle(false, EventResetMode.ManualReset, signal);
            using var concurrent = new IsolatedShellOverlay.Client(start =>
            {
                start.FileName = Path.ChangeExtension(typeof(OverlayShutdownChecks).Assembly.Location, ".exe");
                string pipe = start.ArgumentList[1], parent = start.ArgumentList[2];
                start.ArgumentList.Clear();
                foreach (string arg in new[] { "--fake-overlay-worker", pipe, parent, "hang:" + signal }) start.ArgumentList.Add(arg);
                return Process.Start(start);
            }, TimeSpan.FromSeconds(30));
            var query = Task.Run(() => concurrent.Query("dispose while reading"));
            check(ready.WaitOne(5000), "the worker must confirm that a request is in flight");
            var closing = Task.Run(concurrent.Dispose);
            check(Task.WaitAll([query, closing], 5000), "Dispose must cancel an in-flight read without waiting for its 30-second timeout");
            check(query.IsCompletedSuccessfully && !query.Result.Success, "shutdown must return fallback, not leave a faulted query Task");
            concurrent.Dispose();
            check(disposedStacks.Count == 0, "concurrent shutdown must not access an already closed pipe");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= Capture; }
    }
}
