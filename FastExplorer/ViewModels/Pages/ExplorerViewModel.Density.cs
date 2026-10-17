using System.Windows;
using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private DisplayDensity _displayDensity = DisplayDensity.Standard;
    private double _temporaryZoom = 1;

    public DisplayDensity DisplayDensity => _displayDensity;
    public double TemporaryZoom => _temporaryZoom;
    private (double Height, double Font, double Icon, double Padding) DensitySizes => _displayDensity switch
    {
        DisplayDensity.Compact => (20, 10.5, 16, 1),
        DisplayDensity.Comfortable => (30, 14, 20, 4),
        _ => (24, 13, 18, 2)
    };

    public double ListViewFontSize => Math.Clamp(DensitySizes.Font * _temporaryZoom, 8, 24);
    public double ListViewItemHeight => DensitySizes.Height * _temporaryZoom;
    public double DetailsIconSize => Math.Clamp(DensitySizes.Icon * _temporaryZoom, 12, 40);
    public double CloudStatusIconSize => Math.Max(1, Math.Min(16 * _temporaryZoom, ListViewItemHeight - 2 * DensitySizes.Padding * _temporaryZoom));
    public Thickness FileCellPadding => new(0, DensitySizes.Padding * _temporaryZoom, 0, DensitySizes.Padding * _temporaryZoom);
    public Thickness FileItemMargin => new(8, DensitySizes.Padding * _temporaryZoom, 8, DensitySizes.Padding * _temporaryZoom);

    public void ApplyDisplayDensity(DisplayDensity density)
    {
        _displayDensity = Enum.IsDefined(density) ? density : DisplayDensity.Standard;
        _temporaryZoom = 1;
        NotifyDensitySizes();
    }

    public void ZoomFileList(int direction)
    {
        if (direction == 0) return;
        var font = Math.Clamp(ListViewFontSize * (direction > 0 ? 1.1 : 0.9), 8, 24);
        _temporaryZoom = font / DensitySizes.Font;
        NotifyDensitySizes();
    }

    private void NotifyDensitySizes()
    {
        OnPropertyChanged(nameof(DisplayDensity));
        OnPropertyChanged(nameof(TemporaryZoom));
        OnPropertyChanged(nameof(ListViewFontSize));
        OnPropertyChanged(nameof(ListViewItemHeight));
        OnPropertyChanged(nameof(DetailsIconSize));
        OnPropertyChanged(nameof(CloudStatusIconSize));
        OnPropertyChanged(nameof(FileCellPadding));
        OnPropertyChanged(nameof(FileItemMargin));
    }
}
