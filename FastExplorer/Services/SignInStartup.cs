using Windows.ApplicationModel;
using Windows.ApplicationModel.Activation;

namespace FastExplorer.Services;

internal static class SignInStartup
{
    internal const string TaskId = "FastExplorerStartup";

    internal static bool IsActivation(string[] args)
    {
        if (!StoreAutoUpdater.IsPackaged()) return false;
        if (args is ["--startup-task"]) return true;
        if (args.Length != 0) return false;
        // Older systems can ignore uap10:Parameters.
        try { return AppInstance.GetActivatedEventArgs() is IStartupTaskActivatedEventArgs { TaskId: TaskId }; }
        catch (Exception) { return false; }
    }

    internal static async Task<StartupTaskState?> SyncAsync(bool resident, bool? request = null)
    {
        if (!StoreAutoUpdater.IsPackaged()) return null;
        try
        {
            var task = await StartupTask.GetAsync(TaskId);
            if (task.State == StartupTaskState.Enabled && (!resident || request == false))
                task.Disable();
            else if (task.State == StartupTaskState.Disabled && resident && request == true)
                return await task.RequestEnableAsync();
            return task.State;
        }
        catch (Exception ex)
        {
            System.Diagnostics.Trace.WriteLine(ex);
            return null;
        }
    }
}
