using FastExplorer.Helpers;
using FastExplorer.Services;

namespace FastExplorer.Views.Windows;

internal static class TagCreationFlow
{
    internal static Window? ActiveOwner() => Application.Current?.Windows.Cast<Window>()
        .FirstOrDefault(w => w.IsActive) ?? Application.Current?.MainWindow;

    internal static string? Create(Window? owner, TagDatabaseService? database = null)
    {
        var dialog = new TagCreateDialog(database) { Owner = owner ?? ActiveOwner() };
        return dialog.ShowDialog() == true ? dialog.ViewModel.CreatedTagKey : null;
    }

    internal static async Task<string?> CreateAndAssignAsync(Window owner, IEnumerable<string> targets,
        TagDatabaseService? database = null)
    {
        var paths = targets.Where(p => !string.IsNullOrWhiteSpace(p)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        var key = Create(owner, database);
        if (key == null) return null;
        bool assigned;
        try
        {
            assigned = await (database ?? new TagDatabaseService()).AssignCreatedTagAsync(key, paths);
        }
        catch { assigned = false; }
        if (assigned)
        {
            return key;
        }
        var error = new Wpf.Ui.Controls.MessageBox
        {
            Owner = owner,
            Title = LocalizationHelper.GetString("Error"),
            Content = LocalizationHelper.GetString("TagSaveFailed"),
            PrimaryButtonText = LocalizationHelper.GetString("OK")
        };
        await error.ShowDialogAsync();
        return null;
    }
}
