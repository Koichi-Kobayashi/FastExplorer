using System.IO;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    // Keep the old folder watched until navigation succeeds. Record changes to the new
    // folder from before enumeration, including the interval before CurrentPath changes.
    private sealed class PendingDirectoryWatch(ExplorerViewModel owner) : IDisposable
    {
        private FileSystemWatcher? _watcher;
        private int _dirty;
        private bool _started;

        internal void Start(string path)
        {
            if (_started) return;
            _started = true;
            _watcher = owner.OpenFileSystemWatcher(path, this);
        }

        internal void Observe(FileSystemWatcher watcher)
        {
            watcher.Created += Changed;
            watcher.Deleted += Changed;
            watcher.Changed += Changed;
            watcher.Renamed += Changed;
            watcher.Error += Failed;
        }

        private void Changed(object sender, FileSystemEventArgs args)
        {
            // A callback already captured before detachment can run after adoption.
            if (Interlocked.CompareExchange(ref _dirty, 1, 0) == 2 && ReferenceEquals(sender, owner._fileSystemWatcher))
                owner.ScheduleRefresh();
        }

        private void Failed(object sender, System.IO.ErrorEventArgs args)
        {
            if (Interlocked.Exchange(ref _dirty, 3) == 2)
                owner.OnFileSystemWatcherError(sender, args);
        }

        internal bool Adopt(string path)
        {
            if (!_started || owner._watcherSuspendedForPathChange) return false;
            if (_watcher is not { } watcher) return true;
            owner.CleanupFileSystemWatcher();
            owner._watcherPath = path;
            // Publish the watch path to callbacks before detaching the pending handlers.
            owner._fileSystemWatcher = watcher;
            _watcher = null;
            watcher.Created -= Changed;
            watcher.Deleted -= Changed;
            watcher.Changed -= Changed;
            watcher.Renamed -= Changed;
            watcher.Error -= Failed;
            int state = Interlocked.Exchange(ref _dirty, 2);
            if (state == 3) owner.CleanupFileSystemWatcher();
            return state != 0;
        }

        public void Dispose() => _watcher?.Dispose();
    }
}
