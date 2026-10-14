using System.Windows.Controls;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages.SettingsPage
{
    /// <summary>
    /// タグ設定ページを表すクラス
    /// </summary>
    public partial class TagsSettingsPage : UserControl
    {
        /// <summary>
        /// 設定ページのViewModelを取得または設定します
        /// </summary>
        public TagsSettingsViewModel ViewModel { get; }

        /// <summary>
        /// <see cref="TagsSettingsPage"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        public TagsSettingsPage()
        {
            ViewModel = new TagsSettingsViewModel();
            DataContext = this;
            InitializeComponent();
            
            // タグ情報を読み込み
            Loaded += async (s, e) =>
            {
                FastExplorer.Services.TagChangeNotifier.TagsChanged -= TagsChanged;
                FastExplorer.Services.TagChangeNotifier.TagsChanged += TagsChanged;
                await ViewModel.LoadTagsAsync();
            };
            Unloaded += (_, _) => FastExplorer.Services.TagChangeNotifier.TagsChanged -= TagsChanged;
        }

        private async void TagsChanged(object? sender, EventArgs e)
        {
            await Dispatcher.InvokeAsync(() => ViewModel.LoadTagsAsync()).Task.Unwrap();
        }
    }
}
