using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Helpers;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows;

/// <summary>
/// カラーピッカーダイアログ
/// </summary>
public partial class ColorPickerDialog : FluentWindow
{
    /// <summary>
    /// 選択された色
    /// </summary>
    public static readonly DependencyProperty SelectedColorProperty =
        DependencyProperty.Register(
            nameof(SelectedColor),
            typeof(Color),
            typeof(ColorPickerDialog),
            new PropertyMetadata(Colors.White));

    /// <summary>
    /// 選択された色
    /// </summary>
    public Color SelectedColor
    {
        get => (Color)GetValue(SelectedColorProperty);
        set => SetValue(SelectedColorProperty, value);
    }

    /// <summary>
    /// <see cref="ColorPickerDialog"/>クラスの新しいインスタンスを初期化します
    /// </summary>
    /// <param name="initialColor">初期色</param>
    public ColorPickerDialog(Color initialColor)
    {
        InitializeComponent();
        DialogPresentation.Initialize(this);
        DataContext = this;
        SelectedColor = initialColor;
    }

    /// <summary>
    /// OKボタンのクリックイベントハンドラー
    /// </summary>
    private void OkButton_Click(object sender, RoutedEventArgs e)
    {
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
    /// Escapeキー押下イベントハンドラー
    /// </summary>
    private void FluentWindow_PreviewKeyDown(object sender, System.Windows.Input.KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            DialogResult = false;
            e.Handled = true;   // 以降に伝播させない（重要）
            this.Close();
        }
    }
}
