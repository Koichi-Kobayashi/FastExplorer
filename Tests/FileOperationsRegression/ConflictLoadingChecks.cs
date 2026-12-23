using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Services;

internal static partial class Program
{
    [DllImport("kernel32.dll", EntryPoint = "CreateHardLinkW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateConflictHardLink(string link, string file, IntPtr security);

    private static void CheckConflictLoading(string root)
    {
        var source = Directory.CreateDirectory(Path.Combine(root, "read-from")).FullName;
        var target = Directory.CreateDirectory(Path.Combine(root, "read-to")).FullName;
        var operation = new FileTransferContext();
        for (int i = 0; i < 78; i++)
        {
            var item = operation.Plan(Path.Combine(source, $"{i}.txt"), Path.Combine(target, $"{i}.txt"), TransferKind.Copy);
            File.WriteAllText(item.SourcePath, $"new {i}");
            File.WriteAllText(item.DestinationPath, $"old {i}");
        }
        operation.DiscoverConflicts();
        foreach (var item in operation.Items) operation.Conflicts!.Observe(new(item.SourcePath, item.DestinationPath));
        var first = operation.Items[0];
        var last = operation.Items[^1];
        var prompt = new ConflictPrompt(operation, first.SourcePath, first.DestinationPath);
        int finishes = 0;
        var list = new ConflictListView(prompt, _ => finishes++) { Width = 720, MaxHeight = 440 };
        var loading = list.InitializeAsync();
        list.SetAll(ConflictAction.Skip);
        Assert(list.CanContinue && list.Rows.All(r => r.Details == null), "No-op skips blocked on validation.");
        list.Rows[^1].Action = ConflictAction.Replace;
        list.Rows[0].Action = ConflictAction.KeepBoth;
        Assert(!list.CanContinue, "Pending writes were enabled without snapshots.");
        list.ApplyChoices();
        Assert(finishes == 0 && operation.Choices.Count == 0, "Pending writes escaped through Continue.");
        PumpTransfer(loading);
        Assert(list.CanContinue && list.Rows[0].Action == ConflictAction.KeepBoth &&
            list.Rows[^1].Action == ConflictAction.Replace, "Loading changed individual actions.");
        foreach (var row in list.Rows)
        {
            var info = row.Details!;
            Assert(info.Path == row.Path && info.SourceSize == new FileInfo(row.SourcePath).Length &&
                info.DestinationSize == new FileInfo(row.DestinationPath).Length &&
                info.SourceModified == File.GetLastWriteTime(row.SourcePath) &&
                info.DestinationModified == File.GetLastWriteTime(row.DestinationPath), "Detail values were swapped or stale.");
        }

        static T? FindChild<T>(DependencyObject element) where T : DependencyObject
        {
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(element); i++)
            {
                var child = VisualTreeHelper.GetChild(element, i);
                if (child is T found) return found;
                if (FindChild<T>(child) is { } inner) return inner;
            }
            return null;
        }
        list.Measure(new Size(720, 440));
        list.Arrange(new Rect(0, 0, 720, 440));
        list.UpdateLayout();
        foreach (int index in new[] { 0, 77, 0 })
        {
            var row = list.Rows[index];
            list.ConflictRows.ScrollIntoView(row);
            list.UpdateLayout();
            var container = (ListBoxItem)list.ConflictRows.ItemContainerGenerator.ContainerFromIndex(index);
            Assert(container != null && FindChild<ShellIconImage>(container)?.Item?.FullPath == row.SourcePath,
                "Recycled container showed another file's icon.");
            Assert(FindChild<ComboBox>(container!)?.SelectedValue is ConflictAction action &&
                action == (index == 0 ? ConflictAction.KeepBoth : ConflictAction.Replace), "Recycling lost a selection.");
        }
        list.StopLoading();
        list.ApplyChoices();
        Assert(finishes == 0, "A closed list could still commit.");

        using (File.Open(last.SourcePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            var locked = new ConflictListView(prompt, _ => finishes++);
            locked.SetAll(ConflictAction.Replace);
            PumpTransfer(locked.InitializeAsync());
            Assert(!locked.CanContinue && locked.Rows[^1].Error != null, "A locked source allowed replacement.");
            locked.Rows[^1].Action = ConflictAction.Skip;
            Assert(locked.CanContinue, "An unreadable skipped row blocked other files.");
            locked.Rows[^1].Action = ConflictAction.KeepBoth;
            Assert(!locked.CanContinue, "A failed comparison could be reused.");
            locked.StopLoading();
        }

        for (int i = 0; i < 10; i++)
        {
            var stopped = new ConflictListView(prompt, _ => finishes++);
            var task = stopped.InitializeAsync();
            stopped.StopLoading();
            stopped.StopLoading();
            PumpTransfer(task);
            Assert(stopped.Rows.All(r => r.Details == null && r.Error == null), "Closed list received late updates.");
        }
        var skip = new ConflictListView(prompt, answer => { Assert(answer == "No", "Skip became overwrite."); finishes++; });
        var read = skip.InitializeAsync();
        skip.SetAll(ConflictAction.Skip);
        skip.ApplyChoices();
        PumpTransfer(read);
        Assert(finishes == 1 && operation.Choices.Count == 77 && skip.Rows.All(r => r.Details == null),
            "Continue did not stop unneeded reads.");
        File.Delete(last.DestinationPath);
        var service = new FileSystemService((_, _) => { });
        var transfer = service.CopyItemWithResultAsync(last.SourcePath, last.DestinationPath, operation, item: last);
        PumpTransfer(transfer);
        Assert(last.Status == TransferStatus.Skipped && !File.Exists(last.DestinationPath), "Skip created a missing destination.");

        var path = new ConflictPath(first.SourcePath, first.DestinationPath);
        File.WriteAllText(path.Source + ":user", "original");
        using var cancellation = new CancellationTokenSource();
        var snapshot = ConflictDetails.Capture(path, cancellation.Token).Snapshot;
        snapshot.Validate(path.Source, path.Destination);
        var modified = File.GetLastWriteTimeUtc(path.Source);
        File.WriteAllText(path.Source + ":user", "replaced");
        File.SetLastWriteTimeUtc(path.Source, modified);
        bool rejected = false;
        try { snapshot.Validate(path.Source, path.Destination); }
        catch (IOException) { rejected = true; }
        Assert(rejected, "Same-length named-stream edit bypassed validation.");
        cancellation.Cancel();
        bool cancelled = false;
        try { ConflictDetails.Capture(path, cancellation.Token); }
        catch (OperationCanceledException) { cancelled = true; }
        Assert(cancelled, "Snapshot ignored cancellation.");

        var alias = Path.Combine(target, "alias.txt");
        Assert(CreateConflictHardLink(alias, path.Destination, IntPtr.Zero), "Hard link fixture failed.");
        var destinationTime = File.GetLastWriteTimeUtc(path.Destination);
        var approved = ConflictDetails.Capture(path).Snapshot with { Answer = "Yes" };
        File.WriteAllText(alias, "other");
        File.SetLastWriteTimeUtc(alias, destinationTime);
        var linked = new FileTransferContext();
        linked.SetChoice(path.Source, path.Destination, approved);
        var changed = service.CopyItemWithResultAsync(path.Source, path.Destination, linked);
        PumpTransfer(changed);
        Assert(changed.Result.Status == TransferStatus.Failed && File.ReadAllText(path.Destination) == "other",
            "A write through a hard link bypassed the saved version.");

        var race = new FileTransferContext();
        race.SetChoice(path.Source, path.Destination, ConflictDetails.Capture(path).Snapshot with { Answer = "Yes" });
        int checks = 0;
        var vanished = service.CopyItemWithResultAsync(path.Source, path.Destination, race, validateDestination: () =>
        {
            if (++checks == 2) File.Delete(path.Destination);
        });
        PumpTransfer(vanished);
        Assert(vanished.Result.Status == TransferStatus.Failed && !File.Exists(path.Destination) &&
            File.ReadAllText(alias) == "other", "Target vanished between validation and publication preparation.");

        var many = new FileTransferContext();
        for (int i = 0; i < TransferConflicts.EntryLimit + 3; i++)
            many.Plan(Path.Combine(source, $"extra{i}"), Path.Combine(target, $"extra{i}"), TransferKind.Copy);
        foreach (var item in many.Items.TakeLast(3))
        {
            File.WriteAllText(item.SourcePath, "new");
            File.WriteAllText(item.DestinationPath, "old");
        }
        many.DiscoverConflicts();
        var current = many.Items[^3];
        many.ObserveConflict(new(current.SourcePath, current.DestinationPath));
        var pending = new ConflictPrompt(many, current.SourcePath, current.DestinationPath);
        Assert(pending.KnownPending.Count == 3, "Discovery beyond the budget fell back to one dialog per file.");
    }
}
