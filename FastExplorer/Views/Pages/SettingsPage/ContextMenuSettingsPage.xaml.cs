using System;
using System.ComponentModel;
using System.Windows.Controls;
using System.Windows;
using System.Windows.Data;
using Wpf.Ui.Controls;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages.SettingsPage
{
    /// <summary>
    /// 右クリックメニューの設定ページ
    /// </summary>
    public partial class ContextMenuSettingsPage : UserControl
    {
        private bool _isUpdatingFromViewModel = false;
        private bool _isAddingContextMenuFavorite;

        /// <summary>
        /// 設定ページのViewModelを取得または設定します
        /// </summary>
        public SettingsViewModel ViewModel { get; }

        /// <summary>
        /// <see cref="ContextMenuSettingsPage"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="viewModel">設定ページのViewModel</param>
        public ContextMenuSettingsPage(SettingsViewModel viewModel)
        {
            ViewModel = viewModel;
            DataContext = this;
            InitializeComponent();
            // テーマ変更でもLoadedが再発火するため、作成時だけ読み込んで一覧と選択を維持する。
            ViewModel.ReloadContextMenuFavorites();

            // ContextMenuTypeプロパティの変更を監視
            ViewModel.PropertyChanged += ViewModel_PropertyChanged;

            // ContextMenuTypeに基づいてComboBoxの選択を設定
            UpdateComboBoxSelection();

        }

        private void ViewModel_PropertyChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(ViewModel.ContextMenuType))
            {
                UpdateComboBoxSelection();
            }

        }

        private async void AddContextMenuFavorite_Click(object sender, RoutedEventArgs e)
        {
            if (_isAddingContextMenuFavorite) return;
            var host = FastExplorer.Views.Windows.MainWindow.GetContentDialogHost(Window.GetWindow(this));
            if (host == null) return;
            _isAddingContextMenuFavorite = true;
            AddContextMenuFavoriteButton.IsEnabled = false;
            try
            {
                var picker = ViewModel.CreateContextCommandPicker();
                var dialog = new ContentDialog(host)
                {
                    Title = "よく使う操作を追加",
                    Content = new ContextCommandPicker(picker),
                    PrimaryButtonText = LocalizationHelper.GetString("Add", "追加"),
                    CloseButtonText = LocalizationHelper.GetString("Cancel", "キャンセル"),
                    DefaultButton = ContentDialogButton.Primary
                };
                ContentDialogPresentation.ApplyTheme(dialog);
                dialog.SetBinding(ContentDialog.IsPrimaryButtonEnabledProperty,
                    new Binding(nameof(picker.CanAdd)) { Source = picker });
                if (await dialog.ShowAsync() == ContentDialogResult.Primary)
                    ViewModel.AddContextMenuFavorites(picker.Candidates);
            }
            finally
            {
                _isAddingContextMenuFavorite = false;
                AddContextMenuFavoriteButton.IsEnabled = true;
            }
        }

        private void UpdateComboBoxSelection()
        {
            if (_isUpdatingFromViewModel)
                return;

            _isUpdatingFromViewModel = true;
            try
            {
                // ThemedShellは削除されたため、OSStandardにマッピング
                var menuType = ViewModel.ContextMenuType;
                if (menuType == Services.ContextMenuType.ThemedShell)
                {
                    // ThemedShellが選択されていた場合はOSStandardに変換
                    ViewModel.ContextMenuType = Services.ContextMenuType.OSStandard;
                    menuType = Services.ContextMenuType.OSStandard;
                }

                // インデックス0=OSStandard、1=Custom
                var expectedIndex = menuType == Services.ContextMenuType.Custom ? 1 : 0;
                if (ContextMenuTypeComboBox.SelectedIndex != expectedIndex)
                {
                    ContextMenuTypeComboBox.SelectedIndex = expectedIndex;
                }
            }
            finally
            {
                _isUpdatingFromViewModel = false;
            }
        }

        private void ContextMenuTypeComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isUpdatingFromViewModel)
                return;

            var selectedIndex = ContextMenuTypeComboBox.SelectedIndex;
            // インデックス0=OSStandard、1=Custom（ThemedShellは削除されたため）
            if (selectedIndex >= 0 && selectedIndex <= 1)
            {
                var newValue = selectedIndex == 0 ? Services.ContextMenuType.OSStandard : Services.ContextMenuType.Custom;
                if (ViewModel.ContextMenuType != newValue)
                {
                    ViewModel.ContextMenuType = newValue;
                }
            }
        }

    }
}
