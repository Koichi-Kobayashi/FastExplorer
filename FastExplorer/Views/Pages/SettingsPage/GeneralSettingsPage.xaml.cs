using System;
using System.ComponentModel;
using System.Windows.Controls;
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

        private void DateFormatComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isUpdatingFromViewModel)
            {
                return; // ViewModelからの更新の場合は処理しない
            }

            if (DateFormatComboBox.SelectedIndex >= 0 && DateFormatComboBox.SelectedIndex <= 2)
            {
                var newValue = (DateFormatType)DateFormatComboBox.SelectedIndex;
                System.Diagnostics.Debug.WriteLine($"GeneralSettingsPage: DateFormat ComboBox selection changed to index {DateFormatComboBox.SelectedIndex}, value = {newValue}");
                
                // ViewModelの値と異なる場合のみ更新
                if (ViewModel.DateFormat != newValue)
                {
                    ViewModel.DateFormat = newValue;
                }
                
                // 日付形式の例を更新
                UpdateDateFormatExample();
            }
        }

        private void UpdateDateFormatComboBoxSelection()
        {
            if (!_isUpdatingFromViewModel)
            {
                _isUpdatingFromViewModel = true;
                try
                {
                    var expectedIndex = (int)ViewModel.DateFormat;
                    if (DateFormatComboBox.SelectedIndex != expectedIndex)
                    {
                        System.Diagnostics.Debug.WriteLine($"GeneralSettingsPage: Updating DateFormat ComboBox selection to index {expectedIndex} (value = {ViewModel.DateFormat})");
                        DateFormatComboBox.SelectedIndex = expectedIndex;
                    }
                }
                finally
                {
                    _isUpdatingFromViewModel = false;
                }
            }
        }

        /// <summary>
        /// 日付形式の例を更新します
        /// </summary>
        private void UpdateDateFormatExample()
        {
            // 選択された形式に基づいて例を生成
            string exampleText;
            switch (ViewModel.DateFormat)
            {
                case DateFormatType.App:
                    // アプリ形式の例: 相対時間と日本語形式
                    var now = DateTime.Now;
                    var recentDate = now.AddSeconds(-5);
                    var oldDate = new DateTime(2020, 12, 31, 14, 30, 0);
                    exampleText = $"例: {DateFormatHelper.FormatDate(recentDate, DateFormatType.App)}, {DateFormatHelper.FormatDate(oldDate, DateFormatType.App)}";
                    break;
                case DateFormatType.System:
                    // システム形式の例
                    var systemDate1 = new DateTime(2025, 12, 21, 16, 10, 0);
                    var systemDate2 = new DateTime(2020, 12, 31, 14, 30, 0);
                    exampleText = $"例: {DateFormatHelper.FormatDate(systemDate1, DateFormatType.System)}, {DateFormatHelper.FormatDate(systemDate2, DateFormatType.System)}";
                    break;
                case DateFormatType.Universal:
                    // ユニバーサル形式の例
                    var universalDate1 = new DateTime(2025, 12, 21, 16, 10, 52);
                    var universalDate2 = new DateTime(2020, 12, 31, 14, 30, 0);
                    exampleText = $"例: {DateFormatHelper.FormatDate(universalDate1, DateFormatType.Universal)}, {DateFormatHelper.FormatDate(universalDate2, DateFormatType.Universal)}";
                    break;
                default:
                    exampleText = "例: 2025/12/21 16:10, 2020/12/31 14:30";
                    break;
            }
            
            DateFormatExampleTextBlock.Text = exampleText;
        }
    }
}

