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
    /// 全般設定ページを表すクラス
    /// </summary>
    public partial class GeneralSettingsPage : UserControl
    {
        private bool _isUpdatingFromViewModel = false;
        private bool _isAddingContextMenuFavorite;

        // 日付形式の例で使用する定数（メモリ割り当てを削減）
        private static readonly DateTime ExampleOldDate = new DateTime(2020, 12, 31, 14, 30, 0);
        private static readonly DateTime ExampleSystemDate1 = new DateTime(2025, 12, 21, 16, 10, 0);
        private static readonly DateTime ExampleSystemDate2 = new DateTime(2020, 12, 31, 14, 30, 0);
        private static readonly DateTime ExampleUniversalDate1 = new DateTime(2025, 12, 21, 16, 10, 52);
        private static readonly DateTime ExampleUniversalDate2 = new DateTime(2020, 12, 31, 14, 30, 0);

        /// <summary>
        /// 設定ページのViewModelを取得または設定します
        /// </summary>
        public SettingsViewModel ViewModel { get; }

        /// <summary>
        /// <see cref="GeneralSettingsPage"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="viewModel">設定ページのViewModel</param>
        public GeneralSettingsPage(SettingsViewModel viewModel)
        {
            ViewModel = viewModel;
            DataContext = this;
            InitializeComponent();
            Loaded += (_, _) => ViewModel.ReloadContextMenuFavorites();
            
            // ContextMenuTypeプロパティの変更を監視
            ViewModel.PropertyChanged += ViewModel_PropertyChanged;
            
            // ContextMenuTypeに基づいてComboBoxの選択を設定
            UpdateComboBoxSelection();
            
            // DateFormatに基づいてComboBoxの選択を設定
            UpdateDateFormatComboBoxSelection();
            
            // 日付形式の例を更新
            UpdateDateFormatExample();
        }

        private void ViewModel_PropertyChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(ViewModel.ContextMenuType))
            {
                UpdateComboBoxSelection();
            }
            else if (e.PropertyName == nameof(ViewModel.DateFormat))
            {
                UpdateDateFormatComboBoxSelection();
                UpdateDateFormatExample();
            }
        }

        private async void AddContextMenuFavorite_Click(object sender, RoutedEventArgs e)
        {
            if (_isAddingContextMenuFavorite) return;
            var host = Window.GetWindow(this)?.FindName("RootContentDialog") as ContentDialogHost;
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

        private void DateFormatComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isUpdatingFromViewModel)
                return;

            var selectedIndex = DateFormatComboBox.SelectedIndex;
            if (selectedIndex >= 0 && selectedIndex <= 2)
            {
                var newValue = (DateFormatType)selectedIndex;
                if (ViewModel.DateFormat != newValue)
                {
                    ViewModel.DateFormat = newValue;
                }
                UpdateDateFormatExample();
            }
        }

        private void UpdateDateFormatComboBoxSelection()
        {
            if (_isUpdatingFromViewModel)
                return;

            _isUpdatingFromViewModel = true;
            try
            {
                var expectedIndex = (int)ViewModel.DateFormat;
                if (DateFormatComboBox.SelectedIndex != expectedIndex)
                {
                    DateFormatComboBox.SelectedIndex = expectedIndex;
                }
            }
            finally
            {
                _isUpdatingFromViewModel = false;
            }
        }

        /// <summary>
        /// 日付形式の例を更新します
        /// </summary>
        private void UpdateDateFormatExample()
        {
            // 選択された形式に基づいて例を生成（定数を使用してメモリ割り当てを削減）
            var format = ViewModel.DateFormat;
            var examplePrefix = LocalizationHelper.GetString("Example", "例: ");
            string exampleText = format switch
            {
                DateFormatType.App => $"{examplePrefix}{DateFormatHelper.FormatDate(DateTime.Now.AddSeconds(-5), DateFormatType.App)}, {DateFormatHelper.FormatDate(ExampleOldDate, DateFormatType.App)}",
                DateFormatType.System => $"{examplePrefix}{DateFormatHelper.FormatDate(ExampleSystemDate1, DateFormatType.System)}, {DateFormatHelper.FormatDate(ExampleSystemDate2, DateFormatType.System)}",
                DateFormatType.Universal => $"{examplePrefix}{DateFormatHelper.FormatDate(ExampleUniversalDate1, DateFormatType.Universal)}, {DateFormatHelper.FormatDate(ExampleUniversalDate2, DateFormatType.Universal)}",
                _ => $"{examplePrefix}2025/12/21 16:10, 2020/12/31 14:30"
            };
            
            DateFormatExampleTextBlock.Text = exampleText;
        }
    }
}
