using FastExplorer.Helpers;
using FastExplorer.ViewModels.Windows;
using System.Windows;
using System.Windows.Input;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows
{
    /// <summary>
    /// TagEditDialog.xaml の相互作用ロジック
    /// </summary>
    public partial class TagEditDialog : FluentWindow
    {
        /// <summary>
        /// ViewModel
        /// </summary>
        public TagEditDialogViewModel ViewModel { get; }
        private readonly CancellationTokenSource _loadCancellation = new();

        /// <summary>
        /// <see cref="TagEditDialog"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="filePath">編集対象のファイルパス</param>
        public TagEditDialog(string filePath)
        {
            InitializeComponent();
            ViewModel = new TagEditDialogViewModel(filePath);
            DataContext = this;
            
            // タグ情報を読み込み
            Loaded += async (s, e) =>
            {
                await ViewModel.LoadTagsAsync(_loadCancellation.Token);
            };
            Closed += (_, _) => _loadCancellation.Cancel();
        }

        /// <summary>
        /// OKボタンのクリックイベントハンドラー
        /// </summary>
        private async void OkButton_Click(object sender, RoutedEventArgs e)
        {
            var success = await ViewModel.SaveTagsAsync(_loadCancellation.Token);
            if (!IsLoaded) return;
            if (success)
            {
                DialogResult = true;
                Close();
            }
            else
            {
                // エラーが発生した場合はメッセージを表示
                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("Error", "エラー"),
                    Content = LocalizationHelper.GetString("TagSaveFailed", "タグの保存に失敗しました。"),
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
}
