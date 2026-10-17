using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private CloudStatusSession? _cloudStatus;
    public CloudStatusSession CloudStatus
    {
        get
        {
            if (_cloudStatus == null)
            {
                _cloudStatus = new();
                _cloudStatus.SetActive(IsTabVisible && !_isClosed);
                _cloudStatus.SetPath(CurrentPath);
            }
            return _cloudStatus;
        }
    }
    private void CloudPathChanged() => _cloudStatus?.SetPath(CurrentPath);
}
