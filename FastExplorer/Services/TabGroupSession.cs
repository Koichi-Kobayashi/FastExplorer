using System.Windows.Media;
using Wpf.Ui.Controls;

namespace FastExplorer.Services;

/// <summary>JSON snapshot only. The live Top/Side state is WPF-UI's TabGroup.</summary>
public sealed class TabGroupSession
{
    public string Id { get; set; } = string.Empty;
    public string Header { get; set; } = string.Empty;
    public string Color { get; set; } = "#FF1E90FF";
    public bool IsExpanded { get; set; } = true;

    public static TabGroupSession Capture(TabGroup group) => new()
    {
        Id = group.Id, Header = group.Header, Color = group.Color.ToString(), IsExpanded = group.IsExpanded
    };

    public TabGroup Restore()
    {
        var color = Colors.DodgerBlue;
        if (FastExplorer.Helpers.Converter.FastColorConverter.TryParseHexColor(Color, out var parsed)) color = parsed;
        return new TabGroup { Id = Id, Header = Header, Color = color, IsExpanded = IsExpanded };
    }
}
