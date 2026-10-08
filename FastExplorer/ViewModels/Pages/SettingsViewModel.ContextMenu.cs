using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.Input;

namespace FastExplorer.ViewModels.Pages;

public partial class SettingsViewModel
{
    public ObservableCollection<string> ContextMenuFavorites { get; } = new();

    [ObservableProperty]
    private string? _selectedContextMenuFavorite;

    public bool ShowLegacyContextMenu
    {
        get => _windowSettingsService?.GetSettings().ShowLegacyContextMenu ?? true;
        set
        {
            if (_windowSettingsService == null) return;
            var settings = _windowSettingsService.GetSettings();
            settings.ShowLegacyContextMenu = value;
            _windowSettingsService.SaveSettings(settings);
            OnPropertyChanged();
        }
    }

    public void ReloadContextMenuFavorites()
    {
        ContextMenuFavorites.Clear();
        foreach (var id in _windowSettingsService?.GetSettings().ContextMenuFavorites ?? new List<string>())
            ContextMenuFavorites.Add(id);
    }

    public ContextCommandPickerViewModel CreateContextCommandPicker()
    {
        ReloadContextMenuFavorites();
        return new ContextCommandPickerViewModel(ContextMenuFavorites);
    }

    public void AddContextMenuFavorites(IEnumerable<ContextCommandCandidate> candidates)
    {
        // Re-read before saving so an older picker cannot overwrite newer settings.
        ReloadContextMenuFavorites();
        var known = Models.ContextCommandCatalog.BuiltInCommands.Select(command => command.Id).ToHashSet(StringComparer.Ordinal);
        var registered = ContextMenuFavorites.ToHashSet(StringComparer.Ordinal);
        string? added = null;
        foreach (var candidate in candidates.Where(candidate => candidate.CanSelect && candidate.IsSelected))
        {
            if (!known.Contains(candidate.Id) || !registered.Add(candidate.Id)) continue;
            ContextMenuFavorites.Add(candidate.Id);
            added = candidate.Id;
        }
        if (added == null) return;
        SelectedContextMenuFavorite = added;
        SaveContextMenuFavorites();
    }

    [RelayCommand]
    private void MoveContextMenuFavoriteUp() => MoveContextMenuFavorite(-1);
    [RelayCommand]
    private void MoveContextMenuFavoriteDown() => MoveContextMenuFavorite(1);
    [RelayCommand]
    private void RemoveContextMenuFavorite()
    {
        if (SelectedContextMenuFavorite == null) return;
        ContextMenuFavorites.Remove(SelectedContextMenuFavorite);
        SaveContextMenuFavorites();
    }
    private void MoveContextMenuFavorite(int delta)
    {
        if (SelectedContextMenuFavorite == null) return;
        int index = ContextMenuFavorites.IndexOf(SelectedContextMenuFavorite);
        int target = index + delta;
        if (index < 0 || target < 0 || target >= ContextMenuFavorites.Count) return;
        var selected = SelectedContextMenuFavorite;
        ContextMenuFavorites.Move(index, target);
        SelectedContextMenuFavorite = selected;
        SaveContextMenuFavorites();
    }
    private void SaveContextMenuFavorites()
    {
        if (_windowSettingsService == null) return;
        var settings = _windowSettingsService.GetSettings();
        settings.ContextMenuFavorites = ContextMenuFavorites.ToList();
        _windowSettingsService.SaveSettings(settings);
    }
}
