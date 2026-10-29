using System.Diagnostics;
using System.IO;
using System.Runtime.ExceptionServices;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckCancellationExceptionFlow(string root)
    {
        foreach (int depth in new[] { 0, 3 })
        {
            string folder = Path.Combine(root, "cancellation-exception-flow-" + depth);
            string source = Path.Combine(folder, "source"), target = Path.Combine(folder, "target");
            string sourceLeaf = source, targetLeaf = target;
            for (int i = 0; i < depth; i++) { sourceLeaf = Path.Combine(sourceLeaf, "child"); targetLeaf = Path.Combine(targetLeaf, "child"); }
            Directory.CreateDirectory(sourceLeaf); Directory.CreateDirectory(targetLeaf);
            for (int i = 0; i < 100; i++)
            {
                File.WriteAllText(Path.Combine(sourceLeaf, $"{i:D3}.txt"), "incoming");
                File.WriteAllText(Path.Combine(targetLeaf, $"{i:D3}.txt"), "original");
            }
            var operation = new FileTransferContext();
            var traces = new List<string>();
            int unobserved = 0;
            void Observe(object? sender, FirstChanceExceptionEventArgs args)
            {
                if (args.Exception is TransferCancelledException)
                    lock (traces) traces.Add($"thread={Environment.CurrentManagedThreadId}\n" + new StackTrace(1, true));
            }
            void Unobserved(object? sender, UnobservedTaskExceptionEventArgs args) => Interlocked.Increment(ref unobserved);
            AppDomain.CurrentDomain.FirstChanceException += Observe;
            TaskScheduler.UnobservedTaskException += Unobserved;
            try
            {
                var service = new AnsweringTransferService((_, _) => "Cancel");
                string from = depth == 0 ? Path.Combine(sourceLeaf, "000.txt") : source;
                string to = depth == 0 ? Path.Combine(targetLeaf, "000.txt") : target;
                var transfer = service.CopyItemWithResultAsync(from, to, operation);
                PumpTransfer(transfer);
                Assert(transfer.IsCompletedSuccessfully && transfer.Result.Status == TransferStatus.Cancelled && transfer.Result.Error == null,
                    "The cancellation signal must be converted into a successful Task carrying a Cancelled result.");
                Assert(operation.IsCancellationRequested && service.Prompts == 1, "Cancellation must terminate one operation at its first rejected conflict.");
                Assert(traces.Count > 0 && traces.Count < 30, "Exceptions must be bounded by the active recursion depth, not the 100 pending conflicts.");
                Assert(traces.Any(stack => stack.Contains("ThrowIfCancellationRequested")) &&
                    traces.Any(stack => stack.Contains("ConfirmTransferOverwriteAsync")), "The observed throw site must be the explicit cancellation boundary.");
                Assert(Directory.GetFiles(targetLeaf).All(path => File.ReadAllText(path) == "original"), "No pending destination may be changed by cancellation.");
                Assert(operation.Items.All(item => item.Error == null && item.History == null), "Normal cancellation must not become an error or invalid Undo entry.");
                Console.WriteLine($"CANCEL FLOW depth={depth}; prompts={service.Prompts}; firstChance={traces.Count}; task={transfer.Status}; item={transfer.Result.Status}");
                Console.WriteLine(traces[0]);
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                Assert(unobserved == 0, "Caught transfer cancellation must not leave an unobserved Task fault.");
            }
            finally
            {
                AppDomain.CurrentDomain.FirstChanceException -= Observe;
                TaskScheduler.UnobservedTaskException -= Unobserved;
            }
        }
    }
}
