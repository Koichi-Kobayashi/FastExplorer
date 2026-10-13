using System.Windows.Controls;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private WindowSettingsService? _gridLineSettings;
    private EventHandler? _gridLineHandler;
    public DataGridGridLinesVisibility DetailsGridLinesVisibility => ResolveGridLines(
        _gridLineSettings?.GetSettings().ShowHorizontalGridLines == true,
        _gridLineSettings?.GetSettings().ShowVerticalGridLines == true);

    internal static DataGridGridLinesVisibility ResolveGridLines(bool horizontal, bool vertical) =>
        (horizontal, vertical) switch
        {
            (true, true) => DataGridGridLinesVisibility.All,
            (true, false) => DataGridGridLinesVisibility.Horizontal,
            (false, true) => DataGridGridLinesVisibility.Vertical,
            _ => DataGridGridLinesVisibility.None
        };

    private void InitializeGridLines(WindowSettingsService? settings)
    {
        _gridLineSettings = settings;
        if (settings == null) return;
        _gridLineHandler = (_, _) => OnPropertyChanged(nameof(DetailsGridLinesVisibility));
        settings.GridLinesChanged += _gridLineHandler;
    }

    private void CleanupGridLines()
    {
        if (_gridLineSettings != null && _gridLineHandler != null)
            _gridLineSettings.GridLinesChanged -= _gridLineHandler;
        _gridLineHandler = null;
    }
}
