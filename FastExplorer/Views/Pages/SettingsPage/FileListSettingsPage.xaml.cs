using System.ComponentModel;
using System.Windows.Controls;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages.SettingsPage
{
    public partial class FileListSettingsPage : UserControl
    {
        private bool _isUpdatingFromViewModel;
        private static readonly DateTime ExampleOldDate = new DateTime(2020, 12, 31, 14, 30, 0);
        private static readonly DateTime ExampleSystemDate1 = new DateTime(2025, 12, 21, 16, 10, 0);
        private static readonly DateTime ExampleSystemDate2 = new DateTime(2020, 12, 31, 14, 30, 0);
        private static readonly DateTime ExampleUniversalDate1 = new DateTime(2025, 12, 21, 16, 10, 52);
        private static readonly DateTime ExampleUniversalDate2 = new DateTime(2020, 12, 31, 14, 30, 0);


        public SettingsViewModel ViewModel { get; }
        public FileListSettingsPage(SettingsViewModel viewModel)
        {
            ViewModel = viewModel;
            DataContext = this;
            InitializeComponent();
            ViewModel.PropertyChanged += ViewModel_PropertyChanged;
            UpdateDateFormatComboBoxSelection();
            UpdateDateFormatExample();
        }
        private void ViewModel_PropertyChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName != nameof(ViewModel.DateFormat)) return;
            UpdateDateFormatComboBoxSelection();
            UpdateDateFormatExample();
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
