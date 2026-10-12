using System.Windows;
using System.Windows.Input;
using FastExplorer.Helpers;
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
        private readonly CancellationTokenSource _operationCancellation = new();

        /// <summary>
        /// <see cref="TagCreateDialog"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        public TagCreateDialog()
        {
            InitializeComponent();
            ViewModel = new TagCreateDialogViewModel();
            DataContext = this;
            Closed += (_, _) => _operationCancellation.Cancel();
        }

        /// <summary>
        /// OKボタンのクリックイベントハンドラー
        /// </summary>
        private async void OkButton_Click(object sender, RoutedEventArgs e)
        {
            var success = await ViewModel.SaveAsync(_operationCancellation.Token);
            if (!IsLoaded) return;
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
                    Title = LocalizationHelper.GetString("Error", "エラー"),
                    Content = LocalizationHelper.GetString("TagCreateFailed", "タグの作成に失敗しました。"),
                    PrimaryButtonText = LocalizationHelper.GetString("OK", "OK")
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
        /// 色選択ボタンのクリックイベントハンドラー
        /// </summary>
        private void ColorSelectButton_Click(object sender, RoutedEventArgs e)
        {
            var colorPickerDialog = new ColorPickerDialog(ViewModel.SelectedColor)
            {
                Owner = this
            };

            if (colorPickerDialog.ShowDialog() == true)
            {
                ViewModel.SelectedColor = colorPickerDialog.SelectedColor;
            }
        }

        /// <summary>
        /// キャンセルボタンのクリックイベントハンドラー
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
}
