using FastExplorer.Helpers;
using FastExplorer.ViewModels.Windows;
using System.Windows;
using System.Windows.Input;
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
        private readonly CancellationTokenSource _operationCancellation = new();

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
            DialogPresentation.Initialize(this);
            ViewModel = new TagKeyEditDialogViewModel(key, displayName, color, sortOrder);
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
                    Content = LocalizationHelper.GetString("TagSaveFailed", "タグの保存に失敗しました。"),
                    PrimaryButtonText = LocalizationHelper.GetString("OK", "OK")
                };
                await messageBox.ShowCenteredAsync();
            }
        }

        /// <summary>
        /// 削除ボタンのクリックイベントハンドラー
        /// </summary>
        private async void DeleteButton_Click(object sender, RoutedEventArgs e)
        {
            var success = await ViewModel.DeleteAsync(_operationCancellation.Token);
            if (!IsLoaded) return;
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
        /// Escapeキー押下イベントハンドラー
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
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
