using System.Windows;
using FastExplorer.ViewModels.Windows;
using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;

namespace FastExplorer.Views.Windows
{
    /// <summary>
    /// タグキー編集ダイアログ
    /// </summary>
    public partial class TagKeyEditDialog : FluentWindow
    {
        /// <summary>
        /// ViewModel
        /// </summary>
        public TagKeyEditDialogViewModel ViewModel { get; }

        /// <summary>
        /// <see cref="TagKeyEditDialog"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="key">タグキー</param>
        /// <param name="displayName">表示名</param>
        /// <param name="color">色</param>
        /// <param name="sortOrder">表示順</param>
        public TagKeyEditDialog(string key, string displayName, string color, int sortOrder)
        {
            InitializeComponent();
            ViewModel = new TagKeyEditDialogViewModel(key, displayName, color, sortOrder);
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
                    Content = "タグの保存に失敗しました。",
                    PrimaryButtonText = "OK"
                };
                await messageBox.ShowDialogAsync();
            }
        }

        /// <summary>
        /// 削除ボタンのクリックイベントハンドラー
        /// </summary>
        private async void DeleteButton_Click(object sender, RoutedEventArgs e)
        {
            var success = await ViewModel.DeleteAsync();
            if (success)
            {
                DialogResult = true;
                Close();
            }
            else
            {
                // エラーはViewModel内でメッセージボックスを表示済み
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
