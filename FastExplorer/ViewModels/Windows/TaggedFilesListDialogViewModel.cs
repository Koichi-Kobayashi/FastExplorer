using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Data;
using FastExplorer.Services;
using FastExplorer.Views.Windows;
using Wpf.Ui.Controls;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// タグ設定済みファイル一覧ダイアログのViewModel
    /// </summary>
    public partial class TaggedFilesListDialogViewModel : ObservableObject
    {
        private readonly string? _filterTagKey;
        private readonly TagDatabaseService _database;
        private readonly TagCollectionLoader<TaggedPathItemViewModel> _loader = new();

        public TaggedFilesListDialogViewModel(string? filterTagKey = null, TagDatabaseService? database = null)
        {
            _filterTagKey = string.IsNullOrWhiteSpace(filterTagKey) ? null : filterTagKey;
            _database = database ?? new();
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
        public Task LoadTaggedPathsAsync(CancellationToken cancellationToken = default)
            => _loader.LoadAsync(ct => _database.ReadAsync<ObservableCollection<TaggedPathItemViewModel>?>(async (conn, token) =>
            {
                var paths = _filterTagKey == null
                    ? await TagAssignmentsRepository.GetAllTaggedPathsAsync(conn, null, token)
                    : await TagAssignmentsRepository.GetTaggedPathsByTagKeyAsync(conn, _filterTagKey, null, token);
                return new ObservableCollection<TaggedPathItemViewModel>(paths.Select(p => new TaggedPathItemViewModel
                {
                    Path = p.path, Tags = new ObservableCollection<TagDto>(p.tags)
                }));
            }, null, ct), items => TaggedPaths = items, cancellationToken);

        /// <summary>
        /// パスをダブルクリックしてタグ設定画面を表示します
        /// </summary>
        [RelayCommand]
        private async Task OpenTagEditDialogAsync(TaggedPathItemViewModel? item)
        {
            if (item == null) return;

            var dialog = new TagEditDialog(item.Path) { Owner = TagCreationFlow.ActiveOwner() };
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
