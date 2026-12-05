using System.Globalization;
using System.Windows.Data;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages;

public sealed class TrialDetailsLayoutBinding : MultiBinding
{
    internal static bool IsEnabled { get; } =
#if FASTDATAGRID_TRIAL
        Environment.GetEnvironmentVariable("FASTEXPLORER_FASTDATAGRID") switch
        {
            "1" => true,
            null => AppContext.TryGetSwitch("FastExplorer.FastDataGridTrial", out var enabled) && enabled,
            _ => false
        };
#else
        false;
#endif

    public TrialDetailsLayoutBinding()
    {
        Converter = InitialVisibilityConverter.Instance;
        if (!IsEnabled)
        {
            Bindings.Add(new Binding { Source = false });
            return;
        }

        Bindings.Add(new Binding("ViewModel"));
        foreach (var property in new[]
        {
            nameof(ExplorerViewModel.ViewMode), nameof(ExplorerViewModel.IsHomePage), nameof(ExplorerViewModel.IsNetworkContainer),
            nameof(ExplorerViewModel.IsTagView), nameof(ExplorerViewModel.IsRecycleBinView), nameof(ExplorerViewModel.IsGroupingEnabled),
            nameof(ExplorerViewModel.FilteredItemsView)
        })
            Bindings.Add(new Binding($"ViewModel.{property}"));
    }

    internal static ListCollectionView? GetView(ExplorerViewModel? model) =>
        model is
        {
            ViewMode: ViewMode.Details, IsHomePage: false, IsNetworkContainer: false, IsTagView: false,
            IsRecycleBinView: false, IsGroupingEnabled: false, FilteredItemsView: ListCollectionView view
        } && view.GroupDescriptions.Count == 0 ? view : null;

    private sealed class InitialVisibilityConverter : IMultiValueConverter
    {
        internal static readonly InitialVisibilityConverter Instance = new();

        public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture) =>
            values[0] is ExplorerViewModel model && GetView(model) is not null;

        public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) =>
            throw new NotSupportedException();
    }
}
