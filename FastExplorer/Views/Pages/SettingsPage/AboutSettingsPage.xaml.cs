using System.Windows.Controls;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Windows;

namespace FastExplorer.Views.Pages.SettingsPage
{
    /// <summary>
    /// FastExploreについてのページを表すクラス
    /// </summary>
    public partial class AboutSettingsPage : UserControl
    {
        /// <summary>
        /// 設定ページのViewModelを取得または設定します
        /// </summary>
        public SettingsViewModel ViewModel { get; }

        /// <summary>更新通知の基準となる設定ウィンドウを取得します。</summary>
        public SettingsWindow OwnerWindow { get; }

        /// <summary>
        /// <see cref="AboutSettingsPage"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="viewModel">設定ページのViewModel</param>
        /// <param name="ownerWindow">このページを表示する設定ウィンドウ</param>
        public AboutSettingsPage(SettingsViewModel viewModel, SettingsWindow ownerWindow)
        {
            ViewModel = viewModel;
            OwnerWindow = ownerWindow;
            DataContext = this;
            InitializeComponent();
        }
    }
}

