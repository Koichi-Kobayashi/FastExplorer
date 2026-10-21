using System.Threading;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CompletedDemandWakeupChecks()
    {
        using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim(true);
        using var capacity = new ManualResetEventSlim();
        long clock = 0; int expire = 0, block = 0;
        var cache = new CloudStatusCache(path => {
            if (Interlocked.Exchange(ref block, 0) == 1) { entered.Set(); release.Wait(5000); }
            return Status(path, 2);
        }, () => Interlocked.Read(ref clock));
        cache.CapacityAvailable += () => {
            if (Interlocked.Exchange(ref expire, 0) == 1) { Interlocked.Exchange(ref clock, 100000); capacity.Set(); }
        };
        using var session = Session(cache: cache);
        var view = new CloudStatusImage(cache) { Width = 20, Height = 16, Session = session,
            Item = new FileSystemItem { FullPath = @"C:\CloudFixture\completed-demand" } };
        var window = Show(view);
        try
        {
            PumpUntil(() => view.DisplayedImage != null); Pump();
            release.Reset(); Interlocked.Exchange(ref block, 1); session.Refresh();
            PumpUntil(() => entered.IsSet); Pump();
            // Deliver capacity BEFORE the UI resumes the completed demand. Expire that
            // demand to deterministically exercise its stale-result deferral branch.
            Interlocked.Exchange(ref expire, 1); release.Set();
            Check(capacity.Wait(5000), "Capacity notification must precede the UI continuation.");
            long before = cache.Statistics.Queries;
            PumpUntil(() => view.DisplayedStatus?.Generation == session.Generation && view.DisplayedImage != null);
            Check(cache.Statistics.Queries == before + 1, "One replacement demand must recover without another invalidation or layout.");
        }
        finally { release.Set(); Close(window); }
    }

    private static void RefreshCancellationChecks()
    {
        using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim(true);
        int state = 1, block = 0;
        var cache = new CloudStatusCache(path => {
            int captured = Volatile.Read(ref state);
            if (Interlocked.Exchange(ref block, 0) == 1)
            {
                entered.Set();
                if (!release.Wait(5000)) throw new TimeoutException("Refresh fixture reader was not released.");
            }
            return Status(path, (uint)captured);
        });
        using var session = Session(cache: cache);
        var view = new CloudStatusImage(cache) { Width = 20, Height = 16, Session = session,
            Item = new FileSystemItem { FullPath = @"C:\CloudFixture\refresh-cancellation" } };
        var window = Show(view);
        try
        {
            PumpUntil(() => view.DisplayedStatus != null && view.DisplayedImage != null);
            for (int iteration = 0; iteration < 12; iteration++)
            {
                entered.Reset(); release.Reset(); Interlocked.Exchange(ref state, 1); Interlocked.Exchange(ref block, 1);
                session.Refresh(); PumpUntil(() => entered.IsSet);
                Interlocked.Exchange(ref state, 2); session.Refresh();
                // A theme/layout reset can cancel a shared demand while its replacement
                // is being queued. No additional user refresh/layout may be needed to recover.
                view.NeutralBrush = iteration % 2 == 0 ? Brushes.Gray : Brushes.LightGray;
                release.Set(); long generation = session.Generation;
                PumpUntil(() => view.DisplayedStatus is { State: CloudItemState.AvailableLocally } result &&
                    result.Generation == generation && view.DisplayedImage != null);
                Check(cache.HasCapacity && cache.Statistics.Pending == 0,
                    "Refresh cancellation must drain and leave room for the next visible demand: " + iteration);
                Check(view.DisplayedStatus!.Generation == session.Generation, "Old acquisition must not supply the newest image: " + iteration);
            }
        }
        finally { release.Set(); Close(window); }
    }
}
