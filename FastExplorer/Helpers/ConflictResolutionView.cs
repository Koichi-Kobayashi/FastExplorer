using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Services;

namespace FastExplorer.Helpers;

// All conflict counts share the same content in ContentDialog and its window fallback.
internal sealed class ConflictResolutionView : StackPanel
{
    internal ConflictListView ListView { get; }
    internal static string Text(string key, string fallback) => LocalizationHelper.GetString(key, fallback);
    internal static string FormatSize(long bytes) => string.Format(Text("ConflictSizeBytes", "{0:N0} bytes"), bytes);

    internal ConflictResolutionView(ConflictPrompt prompt, Action<string> finish)
    {
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.Continue);
        ListView = new ConflictListView(prompt, finish);
        Children.Add(ListView);
    }

    internal void StopLoading() => ListView.StopLoading();
    internal bool GoBack() => ListView.CloseDetails();
}
