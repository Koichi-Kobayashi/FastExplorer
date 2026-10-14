using System.Windows;

namespace FastExplorer.Helpers;

/// <summary>一覧から外れた行も祖先を検索せず表示設定を参照する。</summary>
public static class FileListPresentation
{
    public static readonly DependencyProperty RowHeightProperty = DependencyProperty.RegisterAttached(
        "RowHeight", typeof(double), typeof(FileListPresentation), new FrameworkPropertyMetadata(0d, FrameworkPropertyMetadataOptions.Inherits));
    public static double GetRowHeight(DependencyObject value) => (double)value.GetValue(RowHeightProperty);
    public static void SetRowHeight(DependencyObject value, double height) => value.SetValue(RowHeightProperty, height);
    public static readonly DependencyProperty ItemMarginProperty = DependencyProperty.RegisterAttached(
        "ItemMargin", typeof(Thickness), typeof(FileListPresentation), new FrameworkPropertyMetadata(default(Thickness), FrameworkPropertyMetadataOptions.Inherits));
    public static Thickness GetItemMargin(DependencyObject value) => (Thickness)value.GetValue(ItemMarginProperty);
    public static void SetItemMargin(DependencyObject value, Thickness margin) => value.SetValue(ItemMarginProperty, margin);
}
