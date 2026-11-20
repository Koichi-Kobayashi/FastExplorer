using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Helpers.Converter;

namespace FastExplorer.Helpers;

internal sealed class DownloadsDateGroupStyleSelector : StyleSelector
{
    public Style? DateGroupStyle { get; set; }
    public Style? OtherGroupStyle { get; set; }

    public override Style SelectStyle(object item, DependencyObject container) =>
        (item is CollectionViewGroup { Name: DownloadsDateGroupConverter.GroupName }
            ? DateGroupStyle
            : OtherGroupStyle) ?? base.SelectStyle(item, container);
}
