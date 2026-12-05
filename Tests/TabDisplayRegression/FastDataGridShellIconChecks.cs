using System.Collections;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckFastGridShellIcons(WindowSettingsService service, string root)
    {
        var folder = Directory.CreateDirectory(Path.Combine(root, "trial-shell-icons")).FullName;
        const int total = 240;
        const string drive = "000-drive.txt", git = "001-git.txt", plain = "002-plain.txt";
        foreach (string name in new[] { drive, git, plain }) File.WriteAllText(Path.Combine(folder, name), "fixture");
        for (int i = 3; i < total; i++) File.WriteAllText(Path.Combine(folder, $"{i:000}-plain.txt"), "fixture");

        int driveSlot = 1;
        var release = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var cache = new ShellOverlayCache(path =>
        {
            var name = Path.GetFileName(path);
            if (name == drive) release.Task.Wait(TimeSpan.FromSeconds(8));
            return new(true, 0, name == drive ? Volatile.Read(ref driveSlot) : name == git ? 2 : 0, null);
        }, (descriptor, _) =>
        {
            var bitmap = BitmapSource.Create(1, 1, 96, 96, PixelFormats.Pbgra32, null,
                new byte[] { 0, 0, (byte)(descriptor.OverlaySlot * 60), 255 }, 4);
            bitmap.Freeze();
            return bitmap;
        });

        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Trial Shell overlays", service);
        vm.Tabs.Add(tab);
        vm.SelectedTab = tab;
        tab.ViewModel.ViewMode = ViewMode.Details;
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        typeof(ExplorerPage).GetProperty("FastDetailsShellOverlayCache", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(page, cache);
        var window = new Window { Content = page, Width = 1000, Height = 590, ShowInTaskbar = false, ShowActivated = false };

        try
        {
            window.Show();
            Await(tab.ViewModel.TryNavigateToPathAsync(folder));
            Until(() => Icon(drive)?.FallbackSource is not null);
            Assert(Icon(drive) is { } pending && ReferenceEquals(pending.Source, pending.FallbackSource),
                "A name cell displays its normal icon while the Shell provider is waiting.");
            var trial = Descendants<FrameworkElement>(page).Single(element =>
                AutomationProperties.GetAutomationId(element) == "FastDataGridTrial");
            var type = trial.GetType();
            var getTextBounds = type.GetMethod("GetVisibleCellTextBounds")!;
            var textBefore = (Rect)getTextBounds.Invoke(trial, [0, 0])!;

            release.SetResult(true);
            Until(() => Red(Icon(drive)) == 60 && Red(Icon(git)) == 120 &&
                Icon(plain) is { } ordinary && ReferenceEquals(ordinary.Source, ordinary.FallbackSource));
            Assert(!ReferenceEquals(Icon(drive)!.Source, Icon(git)!.Source) && Red(Icon(drive)) == 60 && Red(Icon(git)) == 120,
                "Two files with the same extension can show distinct provider overlays.");
            Assert((Rect)getTextBounds.Invoke(trial, [0, 0])! == textBefore,
                "Replacing the icon with a Shell composite does not move the name text.");
            var scrolling = (ScrollViewer)((Decorator)trial).Child;
            Assert(Icons().Length <= Math.Ceiling(scrolling.ViewportHeight / tab.ViewModel.ListViewItemHeight) + 1 &&
                cache.Statistics.Queries < total && Icons().All(icon => icon.Parent is Canvas { IsHitTestVisible: false }),
                "Requests and controls are limited to visible rows and do not intercept the list.");

            var cutState = CutClipboardState.Current;
            var cutPath = Path.Combine(folder, drive);
            var beforeCut = TextPixels(0);
            var unaffected = TextPixels(1);
            try
            {
                cutState.Apply(91, [cutPath]);
                Until(() => Icon(drive)?.Opacity == 0.55);
                Pump();
                Assert(Icon(git)!.Opacity == 1, "The uncut icon keeps its normal opacity.");
                Assert(!TextPixels(0).SequenceEqual(beforeCut), "The rendered name of the cut item changes.");
                Assert(TextPixels(1).SequenceEqual(unaffected), "An uncut item keeps its rendered name.");
                cutState.Apply(92, []);
                Until(() => Icon(drive)?.Opacity == 1);
                Pump();
                Assert(TextPixels(0).SequenceEqual(beforeCut), "Clearing the cut snapshot restores the drawn name.");
            }
            finally { cutState.Apply(93, []); }

            byte[] TextPixels(int row)
            {
                var surface = (FrameworkElement)type.GetProperty("Surface", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(trial)!;
                var bounds = (Rect)getTextBounds.Invoke(trial, [row, 0])!;
                var start = trial.TranslatePoint(bounds.TopLeft, surface);
                var dpi = VisualTreeHelper.GetDpi(surface);
                var bitmap = new RenderTargetBitmap((int)Math.Ceiling(surface.ActualWidth * dpi.DpiScaleX),
                    (int)Math.Ceiling(surface.ActualHeight * dpi.DpiScaleY), dpi.PixelsPerInchX, dpi.PixelsPerInchY, PixelFormats.Pbgra32);
                bitmap.Render(surface);
                int stride = (int)(160 * dpi.DpiScaleX) * 4;
                int height = (int)((bounds.Height - 6) * dpi.DpiScaleY);
                var pixels = new byte[stride * height];
                bitmap.CopyPixels(new Int32Rect((int)((start.X + 5) * dpi.DpiScaleX),
                    (int)((start.Y + 3) * dpi.DpiScaleY), stride / 4, height), pixels, stride, 0);
                return pixels;
            }

            Volatile.Write(ref driveSlot, 3);
            cache.InvalidateFolder(folder);
            Until(() => Red(Icon(drive)) == 180);
            Assert(Red(Icon(git)) == 120, "Folder invalidation replaces the overlay for its own file.");

            var columns = (IList)type.GetProperty("Columns")!.GetValue(trial)!;
            var move = columns.GetType().GetMethod("Move")!;
            var beforeMove = ((TranslateTransform)Icon(drive)!.RenderTransform).X;
            move.Invoke(columns, [0, 1]);
            Pump();
            Assert(Icon(drive) is { Source: not null } icon && ((TranslateTransform)icon.RenderTransform).X == beforeMove,
                "Keeping the Name column first also keeps the filename overlay aligned.");
            var previous = Icons().ToHashSet();
            type.GetMethod("ScrollToOffsets")!.Invoke(trial, [0d, 60d * tab.ViewModel.ListViewItemHeight]);
            Until(() => Icon(drive) is null && Icon(git) is null && Icon("060-plain.txt")?.Source is not null);
            Assert(Icons().Any(previous.Contains) &&
                Icons().All(icon => ReferenceEquals(icon.Source, icon.FallbackSource)),
                "Scrolling recycles visible icon controls without retaining an old file's badge.");
        }
        finally
        {
            release.TrySetResult(true);
            window.Close();
            tab.ViewModel.CleanupTabResources();
        }

        ShellIconImage[] Icons() => Descendants<ShellIconImage>(page).Where(icon => icon.IsVisible).ToArray();
        ShellIconImage? Icon(string name) => Icons().FirstOrDefault(icon => icon.Item?.Name == name);
        static int Red(ShellIconImage? icon)
        {
            if (icon?.Source is not BitmapSource image || ReferenceEquals(icon.FallbackSource, image)) return -1;
            var data = new byte[4];
            image.CopyPixels(new Int32Rect(image.PixelWidth / 2, image.PixelHeight / 2, 1, 1), data, 4, 0);
            return data[2];
        }

        void Until(Func<bool> condition)
        {
            var elapsed = Stopwatch.StartNew();
            while (!condition())
            {
                if (elapsed.Elapsed >= TimeSpan.FromSeconds(12)) throw new TimeoutException($"Trial Shell overlay did not settle. Drive={Red(Icon(drive))}, Git={Red(Icon(git))}, visible={Icons().Length}, cache={cache.Statistics}.");
                Pump();
                Thread.Sleep(5);
            }
        }
    }
}
