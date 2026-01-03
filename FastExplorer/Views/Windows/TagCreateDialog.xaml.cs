using System.Windows;
using FastExplorer.ViewModels.Windows;
using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;

namespace FastExplorer.Views.Windows
{
    /// <summary>
    /// タグ作成ダイアログ
    /// </summary>
    public partial class TagCreateDialog : FluentWindow
    {
        /// <summary>
        /// ViewModel
        /// </summary>
        public TagCreateDialogViewModel ViewModel { get; }

        /// <summary>
        /// <see cref="TagCreateDialog"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        public TagCreateDialog()
        {
            InitializeComponent();
            ViewModel = new TagCreateDialogViewModel();
            DataContext = this;
        }

        /// <summary>
        /// OKボタンのクリックイベントハンドラー
        /// </summary>
        private async void OkButton_Click(object sender, RoutedEventArgs e)
        {
            var success = await ViewModel.SaveAsync();
            if (success)
            {
                DialogResult = true;
                Close();
            }
            else
            {
                // エラーが発生した場合はメッセージを表示
                var messageBox = new MessageBox
                {
                    Title = "エラー",
                    Content = "タグの作成に失敗しました。",
                    PrimaryButtonText = "OK"
                };
                await messageBox.ShowDialogAsync();
            }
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
        /// 色プレビューボーダーのクリックイベントハンドラー
        /// </summary>
        private void ColorPreviewBorder_MouseLeftButtonDown(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            OpenColorPicker();
        }

        /// <summary>
        /// カラーピッカーボタンのクリックイベントハンドラー
        /// </summary>
        private void ColorPickerButton_Click(object sender, RoutedEventArgs e)
        {
            OpenColorPicker();
        }

        /// <summary>
        /// カラーピッカーダイアログを開く
        /// </summary>
        private void OpenColorPicker()
        {
            var colorPickerDialog = new ColorPickerDialog(ViewModel.Color)
            {
                Owner = this
            };

            if (colorPickerDialog.ShowDialog() == true && !string.IsNullOrEmpty(colorPickerDialog.SelectedColorHex))
            {
                ViewModel.Color = colorPickerDialog.SelectedColorHex;
            }
        }
    }
}
