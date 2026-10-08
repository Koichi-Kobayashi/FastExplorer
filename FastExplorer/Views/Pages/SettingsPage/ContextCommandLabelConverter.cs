using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Views.Pages.SettingsPage;

public sealed class ContextCommandLabelConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
    {
        return FastExplorer.Models.ContextCommandCatalog.GetLabel(value as string ?? "");
    }
    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => throw new NotSupportedException();
}
