using FastExplorer.ViewModels.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows;

/// <summary>
/// カラーピッカーダイアログ
/// </summary>
public partial class ColorPickerDialog : FluentWindow
{
    /// <summary>
    /// ViewModel
    /// </summary>
    public ColorPickerDialogViewModel ViewModel { get; }

    /// <summary>
    /// 選択された色（16進数形式）
    /// </summary>
    public string? SelectedColorHex { get; private set; }

    /// <summary>
    /// <see cref="ColorPickerDialog"/>クラスの新しいインスタンスを初期化します
    /// </summary>
    /// <param name="initialColor">初期色（16進数形式、例: #FF0000）</param>
    public ColorPickerDialog(string? initialColor = null)
    {
        InitializeComponent();
        ViewModel = new ColorPickerDialogViewModel();
        DataContext = this;

        if (!string.IsNullOrEmpty(initialColor))
        {
            ViewModel.SetInitialColor(initialColor);
        }

        // 基本色パレットを設定
        var colorPalette = new[]
        {
            Colors.Black, Colors.DarkGray, Colors.Gray, Colors.LightGray,
            Colors.White, Colors.Red, Colors.Orange, Colors.Yellow,
            Colors.Green, Colors.Cyan, Colors.Blue, Colors.Magenta,
            Colors.Purple, Colors.Pink, Colors.Brown, Colors.Transparent,
            Color.FromRgb(255, 0, 0), Color.FromRgb(255, 128, 0), Color.FromRgb(255, 255, 0),
            Color.FromRgb(128, 255, 0), Color.FromRgb(0, 255, 0), Color.FromRgb(0, 255, 128),
            Color.FromRgb(0, 255, 255), Color.FromRgb(0, 128, 255), Color.FromRgb(0, 0, 255),
            Color.FromRgb(128, 0, 255), Color.FromRgb(255, 0, 255), Color.FromRgb(255, 0, 128),
            Color.FromRgb(192, 192, 192), Color.FromRgb(128, 128, 128), Color.FromRgb(128, 0, 0),
            Color.FromRgb(128, 128, 0), Color.FromRgb(0, 128, 0), Color.FromRgb(0, 128, 128),
            Color.FromRgb(0, 0, 128), Color.FromRgb(128, 0, 128)
        };

        ColorPaletteItemsControl.ItemsSource = colorPalette.Select(c => new SolidColorBrush(c));
    }

    /// <summary>
    /// OKボタンのクリックイベントハンドラー
    /// </summary>
    private void OkButton_Click(object sender, RoutedEventArgs e)
    {
        SelectedColorHex = ViewModel.HexColor;
        DialogResult = true;
        Close();
    }

    /// <summary>
    /// キャンセルボタンのクリックイベントハンドラー
    /// </summary>
    private void CancelButton_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }

    /// <summary>
    /// カラーパレットアイテムのクリックイベントハンドラー
    /// </summary>
    private void ColorPaletteItem_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (sender is Border border && border.Background is SolidColorBrush brush)
        {
            ViewModel.SelectedColor = brush.Color;
        }
    }
}
