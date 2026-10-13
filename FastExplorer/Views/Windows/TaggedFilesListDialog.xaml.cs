using FastExplorer.Helpers;
using FastExplorer.Services;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.ViewModels.Windows;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows
{
    /// <summary>
    /// タグ設定済みファイル一覧ダイアログ
    /// </summary>
    public partial class TaggedFilesListDialog : FluentWindow
    {
        /// <summary>
        /// ViewModel
        /// </summary>
        public TaggedFilesListDialogViewModel ViewModel { get; }
        private readonly CancellationTokenSource _loadCancellation = new();

        /// <summary>
        /// <see cref="TaggedFilesListDialog"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        public TaggedFilesListDialog(string? filterTagKey = null, string? filterDisplayName = null, TagDatabaseService? database = null)
        {
            InitializeComponent();
            DialogPresentation.Initialize(this);
            ViewModel = new TaggedFilesListDialogViewModel(filterTagKey, database);
            DataContext = this;

            // タイトルをフィルタに応じて変更
            if (!string.IsNullOrWhiteSpace(filterTagKey))
            {
                var name = string.IsNullOrWhiteSpace(filterDisplayName) ? filterTagKey : filterDisplayName;
                Title = $"タグ: {name}";
                TitleBar.Title = $"タグ: {name}";
            }
            
            // タグ設定済みパス一覧を読み込み
            Loaded += async (s, e) =>
            {
                await ViewModel.LoadTaggedPathsAsync(_loadCancellation.Token);
            };
            Closed += (_, _) => _loadCancellation.Cancel();
        }

        /// <summary>
        /// DataGridのダブルクリックイベントハンドラー
        /// </summary>
        private async void DataGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (sender is System.Windows.Controls.DataGrid dataGrid && dataGrid.SelectedItem is TaggedPathItemViewModel item)
            {
                await ViewModel.OpenTagEditDialogCommand.ExecuteAsync(item);
            }
        }

        /// <summary>
        /// タグ編集ボタンのクリックイベントハンドラー
        /// </summary>
        private async void TagEditButton_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Wpf.Ui.Controls.Button button && button.CommandParameter is TaggedPathItemViewModel item)
            {
                await ViewModel.OpenTagEditDialogCommand.ExecuteAsync(item);
            }
        }

        /// <summary>
        /// DataGridのPreviewMouseLeftButtonDownイベントハンドラー（タグ列をクリックしたときに行を選択）
        /// </summary>
        private void DataGrid_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (sender is System.Windows.Controls.DataGrid dataGrid)
            {
                // クリックされた位置からDataGridRowを取得
                var hit = System.Windows.Media.VisualTreeHelper.HitTest(dataGrid, e.GetPosition(dataGrid));
                if (hit != null)
                {
                    var row = FindVisualParent<DataGridRow>(hit.VisualHit);
                    if (row != null && row.DataContext is TaggedPathItemViewModel item)
                    {
                        // 行を選択
                        dataGrid.SelectedItem = item;
                        row.IsSelected = true;
                    }
                }
            }
        }

        /// <summary>
        /// ビジュアルツリーから指定された型の親要素を検索します
        /// </summary>
        private static T? FindVisualParent<T>(DependencyObject child) where T : DependencyObject
        {
            var parent = System.Windows.Media.VisualTreeHelper.GetParent(child);
            while (parent != null)
            {
                if (parent is T t)
                {
                    return t;
                }
                parent = System.Windows.Media.VisualTreeHelper.GetParent(parent);
            }
            return null;
        }

        /// <summary>
        /// 閉じるボタンのクリックイベントハンドラー
        /// </summary>
        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }

        /// <summary>
        /// Escapeキー押下イベントハンドラー
        /// </summary>
        private void FluentWindow_PreviewKeyDown(object sender, KeyEventArgs e)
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
