using System.Windows;
using FastExplorer.ViewModels.Windows;
using System.Threading.Tasks;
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
        public static async Task<PropertiesDialog> CreateAsync(string itemPath)
        {
            var model = await PropertiesDialogViewModel.LoadAsync(itemPath);
            return new PropertiesDialog(model);
        }

        private PropertiesDialog(PropertiesDialogViewModel model)
        {
            InitializeComponent();
            ViewModel = model;
            DataContext = this;
            FastExplorer.Helpers.DialogPresentation.Initialize(this);
            FastExplorer.Helpers.DialogEscape.Attach(this, Close);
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


