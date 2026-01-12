using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Data;
using FastExplorer.Views.Windows;
using Microsoft.Data.Sqlite;
using Wpf.Ui.Controls;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// タグ設定済みファイル一覧ダイアログのViewModel
    /// </summary>
    public partial class TaggedFilesListDialogViewModel : ObservableObject
    {
        private readonly string? _filterTagKey;

        public TaggedFilesListDialogViewModel(string? filterTagKey = null)
        {
            _filterTagKey = string.IsNullOrWhiteSpace(filterTagKey) ? null : filterTagKey;
        }

        #region プロパティ

        /// <summary>
        /// タグ設定済みパス一覧
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<TaggedPathItemViewModel> _taggedPaths = new();

        #endregion

        #region メソッド

        /// <summary>
        /// タグ設定済みパス一覧を読み込みます
        /// </summary>
        public async Task LoadTaggedPathsAsync(CancellationToken cancellationToken = default)
        {
            try
            {
                var dbPath = DbInitializer.GetDbPath();
                if (!System.IO.File.Exists(dbPath))
                {
                    TaggedPaths.Clear();
                    return;
                }

                await using var conn = new SqliteConnection($"Data Source={dbPath}");
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);

                // タグ設定済みパスを取得（フィルタありの場合は該当タグのみ）
                IReadOnlyList<TaggedPathDto> taggedPaths;
                if (_filterTagKey is null)
                {
                    taggedPaths = await TagAssignmentsRepository.GetAllTaggedPathsAsync(conn, null, cancellationToken).ConfigureAwait(false);
                }
                else
                {
                    taggedPaths = await TagAssignmentsRepository.GetTaggedPathsByTagKeyAsync(conn, _filterTagKey, null, cancellationToken).ConfigureAwait(false);
                }

                // パス一覧を作成
                var pathsList = new List<TaggedPathItemViewModel>();
                foreach (var taggedPath in taggedPaths)
                {
                    pathsList.Add(new TaggedPathItemViewModel
                    {
                        Path = taggedPath.path,
                        Tags = new ObservableCollection<TagDto>(taggedPath.tags)
                    });
                }

                // UIスレッドで更新
                System.Windows.Application.Current?.Dispatcher.Invoke(() =>
                {
                    TaggedPaths.Clear();
                    foreach (var path in pathsList)
                    {
                        TaggedPaths.Add(path);
                    }
                });
            }
            catch (Exception)
            {
                // エラーが発生した場合は空のリストを設定
                System.Windows.Application.Current?.Dispatcher.Invoke(() =>
                {
                    TaggedPaths.Clear();
                });
            }
        }

        /// <summary>
        /// パスをダブルクリックしてタグ設定画面を表示します
        /// </summary>
        [RelayCommand]
        private async Task OpenTagEditDialogAsync(TaggedPathItemViewModel? item)
        {
            if (item == null) return;

            var dialog = new TagEditDialog(item.Path);
            if (dialog.ShowDialog() == true)
            {
                // タグ設定済みパス一覧を再読み込み
                await LoadTaggedPathsAsync();
            }
        }

        #endregion
    }

    /// <summary>
    /// タグ設定済みパスアイテムのViewModel
    /// </summary>
    public partial class TaggedPathItemViewModel : ObservableObject
    {
        /// <summary>
        /// パス
        /// </summary>
        [ObservableProperty]
        private string _path = string.Empty;

        /// <summary>
        /// タグ一覧
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<TagDto> _tags = new();
    }
}
