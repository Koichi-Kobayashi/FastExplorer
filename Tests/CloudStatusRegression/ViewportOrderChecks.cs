using System.Collections.Concurrent;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void ViewportOrderChecks()
    {
        var order = new ConcurrentQueue<string>();
        using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
        var cache = new CloudStatusCache(path => {
            order.Enqueue(path);
            if (order.Count == 1) { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException("Viewport reader was not released."); }
            return Status(path);
        });
        using var session = Session(cache: cache);
        var canvas = new Canvas { Height = 180, Width = 200 };
        var rows = new List<CloudStatusImage>();
        // Deliberately register realized cells in reverse visual order, as WPF
        // can do after generating/recycling a details-view row batch.
        for (int i = 5; i >= 0; i--)
        {
            var row = new CloudStatusImage(cache) { Width = 20, Height = 16,
                Item = new FileSystemItem { Name = "row" + i, FullPath = @"C:\CloudFixture\row" + i }, Session = session };
            Canvas.SetTop(row, i * 24); canvas.Children.Add(row); rows.Add(row);
        }
        Window? window = null;
        try
        {
            window = Show(canvas); PumpUntil(() => entered.IsSet);
            Check(order.First().EndsWith("row0"), "Initial viewport must request its top row first; actual=" + order.First());
            Check(cache.Statistics.Pending <= 5, "Visible row requests must remain bounded while a provider is slow.");
            bool input = false; window.Dispatcher.BeginInvoke(new Action(() => input = true)); PumpUntil(() => input);
            Check(input && rows.All(row => row.DisplayedStatus == null), "Ordering must not block UI while the first native read is pending.");
            release.Set(); PumpUntil(() => rows.All(row => row.DisplayedStatus != null));
            Check(order.SequenceEqual(Enumerable.Range(0, 6).Select(i => @"C:\CloudFixture\row" + i)), "Request order follows visual coordinates, not registration order.");
        }
        finally { release.Set(); if (window != null) Close(window); }
    }

    private static void ViewportScrollPriorityChecks()
    {
        var order = new ConcurrentQueue<string>();
        using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
        var cache = new CloudStatusCache(path => {
            order.Enqueue(path);
            if (order.Count == 1) { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException("Scroll reader was not released."); }
            return Status(path);
        });
        using var session = Session(cache: cache);
        var stack = new StackPanel(); var rows = new List<CloudStatusImage>();
        for (int i = 0; i < 12; i++)
        {
            var row = new CloudStatusImage(cache) { Height = 24, Width = 20,
                Item = new FileSystemItem { FullPath = @"C:\CloudFixture\scroll" + i }, Session = session };
            stack.Children.Add(row); rows.Add(row);
        }
        var scroll = new ScrollViewer { Content = stack, Height = 120, Width = 200, CanContentScroll = false, VerticalScrollBarVisibility = ScrollBarVisibility.Hidden };
        Window? window = null;
        try
        {
            window = Show(scroll); PumpUntil(() => entered.IsSet);
            for (int i = 0; i < 10; i++) { scroll.ScrollToVerticalOffset((i % 2 == 0 ? 4 : 7) * 24); window.UpdateLayout(); Pump(); }
            Check(cache.Statistics.Pending <= CloudStatusCache.MaxPending && cache.Statistics.States <= CloudStatusCache.MaxStates, "Fast scrolling must not grow the demand queue.");
            release.Set(); PumpUntil(() => rows.Skip(7).All(row => row.DisplayedStatus != null));
            var remaining = order.Skip(1).Select(path => int.Parse(path[(path.LastIndexOf("scroll", StringComparison.Ordinal) + 6)..])).ToArray();
            Check(remaining.SequenceEqual(Enumerable.Range(7, 5)), "Only the final visible rows should query the provider, from the top; actual=" + string.Join(",", remaining));
            Check(order.Count == 6, "Cancelled/recycled rows and shared demands must not add redundant native queries.");
        }
        finally { release.Set(); if (window != null) Close(window); }
    }
}
