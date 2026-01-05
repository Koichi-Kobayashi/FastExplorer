using System.Windows;
using FastExplorer.ViewModels.Windows;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows
{
    /// <summary>
    /// PropertiesDialog.xaml の相互作用ロジック
    /// </summary>
    public partial class PropertiesDialog : FluentWindow
    {
        /// <summary>
        /// ViewModel
        /// </summary>
        public PropertiesDialogViewModel ViewModel { get; }

        /// <summary>
        /// <see cref="PropertiesDialog"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="itemPath">アイテムのパス</param>
        public PropertiesDialog(string itemPath)
        {
            InitializeComponent();
            ViewModel = new PropertiesDialogViewModel(itemPath);
            DataContext = this;
        }

        /// <summary>
        /// 閉じるボタンのクリックイベントハンドラー
        /// </summary>
        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }
    }
}


