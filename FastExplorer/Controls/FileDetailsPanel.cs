using System.Windows;
using System.Windows.Controls;

namespace FastExplorer.Controls;

/// <summary>Creates the file list before measuring its viewport for the first time.</summary>
public sealed class FileDetailsPanel : Grid
{
    private bool _prepared;

    public FileDetailsPanel() => Unloaded += (_, _) =>
    {
        _prepared = false;
        InvalidateMeasure();
    };

    public event EventHandler? Preparing;

    protected override Size MeasureOverride(Size constraint)
    {
        if (!_prepared)
        {
            _prepared = true;
            Preparing?.Invoke(this, EventArgs.Empty);
        }

        return base.MeasureOverride(constraint);
    }
}
