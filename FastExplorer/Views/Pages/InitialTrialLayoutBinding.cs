using System.Globalization;
using System.Windows;
using System.Windows.Data;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages;

public sealed class InitialTrialLayoutBinding : MultiBinding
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

    private static readonly DependencyProperty CompletedProperty = DependencyProperty.RegisterAttached(
        "Completed", typeof(bool), typeof(InitialTrialLayoutBinding), new PropertyMetadata(false));

    public InitialTrialLayoutBinding()
    {
        Converter = InitialVisibilityConverter.Instance;
        if (!IsEnabled)
        {
            Bindings.Add(new Binding { Source = false });
            return;
        }

        // Loaded より前は表示スタイルに任せ、試作グリッドを接続したら通常の表示切り替えに戻す。
        Bindings.Add(new Binding("ViewModel"));
        Bindings.Add(new Binding
        {
            RelativeSource = RelativeSource.Self,
            Path = new PropertyPath("(0)", CompletedProperty)
        });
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

    internal static void Complete(DependencyObject grid) => grid.SetValue(CompletedProperty, true);

    internal static void Reset(DependencyObject grid) => grid.ClearValue(CompletedProperty);

    private sealed class InitialVisibilityConverter : IMultiValueConverter
    {
        internal static readonly InitialVisibilityConverter Instance = new();

        public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture) =>
            values[0] is ExplorerViewModel model && values[1] is false && GetView(model) is not null;

        public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) =>
            throw new NotSupportedException();
    }
}
