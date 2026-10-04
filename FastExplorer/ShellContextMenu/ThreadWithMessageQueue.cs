// Copyright (c) Files Community
// Licensed under the MIT License.

using System.Threading;
using System.Windows.Threading;

namespace FastExplorer.ShellContextMenu
{
    public sealed partial class ThreadWithMessageQueue : Disposable
    {
        private readonly Thread thread;
        private readonly Dispatcher dispatcher;
        private int disposed;

        public ThreadWithMessageQueue()
        {
            var ready = new TaskCompletionSource<Dispatcher>(TaskCreationOptions.RunContinuationsAsynchronously);
            thread = new Thread(() =>
            {
                var owningDispatcher = Dispatcher.CurrentDispatcher;
                SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(owningDispatcher));
                ready.SetResult(owningDispatcher);
                Dispatcher.Run();
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
            dispatcher = ready.Task.GetAwaiter().GetResult();
        }

        public async Task<V> PostMethod<V>(Func<object?> payload)
        {
            if (Volatile.Read(ref disposed) != 0)
                return default!;
            try
            {
                var result = dispatcher.CheckAccess()
                    ? payload()
                    : await dispatcher.InvokeAsync(payload).Task.ConfigureAwait(false);
                return result is V value ? value : default!;
            }
            catch
            {
                return default!;
            }
        }

        public async Task PostMethod(Action payload)
        {
            if (Volatile.Read(ref disposed) != 0)
                return;
            try
            {
                if (dispatcher.CheckAccess())
                    payload();
                else
                    await dispatcher.InvokeAsync(payload).Task.ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                // Shutdown can abort operations that have not started.
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (!disposing || Interlocked.Exchange(ref disposed, 1) != 0)
                return;

            // Drain queued COM work before stopping its owning STA message loop.
            dispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
            if (Thread.CurrentThread != thread)
                thread.Join(TimeSpan.FromSeconds(5));
        }
    }
}
