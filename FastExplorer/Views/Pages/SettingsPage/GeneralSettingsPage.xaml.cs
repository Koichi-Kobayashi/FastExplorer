using System.ComponentModel;
using System.Windows.Controls;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages.SettingsPage
{
    /// <summary>
    /// 全般設定ページを表すクラス
    /// </summary>
    public partial class GeneralSettingsPage : UserControl
    {
        private bool _isUpdatingFromViewModel = false;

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

        private void UpdateComboBoxSelection()
        {
            if (!_isUpdatingFromViewModel)
            {
                _isUpdatingFromViewModel = true;
                try
                {
                    var expectedIndex = (int)ViewModel.ContextMenuType;
                    if (ContextMenuTypeComboBox.SelectedIndex != expectedIndex)
                    {
                        System.Diagnostics.Debug.WriteLine($"GeneralSettingsPage: Updating ComboBox selection to index {expectedIndex} (value = {ViewModel.ContextMenuType})");
                        ContextMenuTypeComboBox.SelectedIndex = expectedIndex;
                    }
                }
                finally
                {
                    _isUpdatingFromViewModel = false;
                }
            }
        }

        private void ContextMenuTypeComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isUpdatingFromViewModel)
            {
                return; // ViewModelからの更新の場合は処理しない
            }

            if (ContextMenuTypeComboBox.SelectedIndex >= 0 && ContextMenuTypeComboBox.SelectedIndex <= 2)
            {
                var newValue = (Services.ContextMenuType)ContextMenuTypeComboBox.SelectedIndex;
                System.Diagnostics.Debug.WriteLine($"GeneralSettingsPage: ComboBox selection changed to index {ContextMenuTypeComboBox.SelectedIndex}, value = {newValue}");
                
                // ViewModelの値と異なる場合のみ更新
                if (ViewModel.ContextMenuType != newValue)
                {
                    ViewModel.ContextMenuType = newValue;
                }
            }
        }
    }
}

