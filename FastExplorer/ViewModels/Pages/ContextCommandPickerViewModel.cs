using CommunityToolkit.Mvvm.ComponentModel;
using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ContextCommandCandidate : ObservableObject
{
    public string Id { get; }
    public string Label { get; }
    public bool IsRegistered { get; }
    public bool CanSelect => !IsRegistered;
    [ObservableProperty] private bool _isSelected;

    public ContextCommandCandidate(ContextCommandDefinition command, bool registered)
    {
        Id = command.Id;
        Label = command.Label;
        IsRegistered = registered;
        _isSelected = registered;
    }
}

public sealed class ContextCommandPickerViewModel : ObservableObject
{
    public IReadOnlyList<ContextCommandCandidate> Candidates { get; }
    public bool CanAdd => Candidates.Any(candidate => candidate.CanSelect && candidate.IsSelected);

    public ContextCommandPickerViewModel(IEnumerable<string> registeredIds)
    {
        var registered = registeredIds.ToHashSet(StringComparer.Ordinal);
        // Shell command IDs are transient. Until handler CLSID + verb resolution is
        // available, only the known built-in catalog can be safely registered.
        Candidates = ContextCommandCatalog.BuiltInCommands
            .Select(command => new ContextCommandCandidate(command, registered.Contains(command.Id))).ToArray();
        foreach (var candidate in Candidates)
            candidate.PropertyChanged += (_, e) =>
            {
                if (e.PropertyName == nameof(ContextCommandCandidate.IsSelected)) OnPropertyChanged(nameof(CanAdd));
            };
    }
}
