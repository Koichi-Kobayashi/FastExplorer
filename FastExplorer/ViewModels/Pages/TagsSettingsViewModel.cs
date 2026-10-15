using FastExplorer.Helpers;
using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Data;
using FastExplorer.Services;
using FastExplorer.Views.Windows;
using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

namespace FastExplorer.ViewModels.Pages
{
    /// <summary>
    /// タグ設定ページのViewModel
    /// </summary>
    public partial class TagsSettingsViewModel : ObservableObject
    {
        private readonly TagDatabaseService _database;
        private readonly TagCollectionLoader<TagItemViewModel> _loader = new();
        public TagsSettingsViewModel(TagDatabaseService? database = null) { _database = database ?? new(); }
        #region プロパティ

        /// <summary>
        /// タグ一覧
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<TagItemViewModel> _tags = new();

        #endregion

        #region メソッド

        /// <summary>
        /// タグ一覧を読み込みます
        /// </summary>
        public Task LoadTagsAsync(CancellationToken cancellationToken = default)
            => _loader.LoadAsync(ct => _database.ReadAsync<ObservableCollection<TagItemViewModel>?>(async (conn, token) =>
            {
                var all = await TagKeysRepository.GetAllTagKeysWithSystemAsync(conn, null, token);
                return new ObservableCollection<TagItemViewModel>(all.Select(t => new TagItemViewModel
                {
                    Key = t.key, DisplayName = t.displayName, Color = t.color,
                    SortOrder = t.sortOrder, IsSystem = t.isSystem
                }));
            }, null, ct), items => Tags = items, cancellationToken);

        /// <summary>
        /// タグを編集します
        /// </summary>
        [RelayCommand]
        private async Task EditTagAsync(TagItemViewModel? tag)
        {
            if (tag == null) return;

            // システムタグは編集不可
            if (tag.IsSystem)
            {
                var messageBox = new MessageBox
                {
                    Title = LocalizationHelper.GetString("Error"),
                    Content = "システムタグは編集できません。",
                    PrimaryButtonText = "OK"
                };
                await messageBox.ShowCenteredAsync();
                return;
            }

            var dialog = new TagKeyEditDialog(tag.Key, tag.DisplayName, tag.Color, tag.SortOrder);
            if (dialog.ShowDialog() == true)
            {
                // タグ一覧を再読み込み
                await LoadTagsAsync();
            }
        }

        /// <summary>
        /// タグを削除します
        /// </summary>
        [RelayCommand]
        private async Task DeleteTagAsync(TagItemViewModel? tag)
        {
            if (tag == null) return;

            // システムタグは削除不可
            if (tag.IsSystem)
            {
                var messageBox = new MessageBox
                {
                    Title = LocalizationHelper.GetString("Error"),
                    Content = "システムタグは削除できません。",
                    PrimaryButtonText = "OK"
                };
                await messageBox.ShowCenteredAsync();
                return;
            }

            // 確認ダイアログ
            var key = tag.Key;
            var confirmMessageBox = new MessageBox
            {
                Title = LocalizationHelper.GetString("Confirmation"),
                Content = $"タグ「{tag.DisplayName}」を削除しますか？",
                PrimaryButtonText = "削除",
                CloseButtonText = "キャンセル"
            };
            var result = await confirmMessageBox.ShowCenteredAsync();
            if (result != MessageBoxResult.Primary)
            {
                return;
            }

            try
            {
                bool deleted = await _database.WriteAsync(async (conn, ct) =>
                {
                    await TagKeysRepository.DeleteTagKeyAsync(conn, key, null, ct);
                });
                if (!deleted) return;

                // ナビゲーション等へタグ変更を通知
                TagChangeNotifier.NotifyTagsChanged(new[] { key });

                // タグ一覧を再読み込み
                await LoadTagsAsync();
            }
            catch (Exception ex)
            {
                var errorMessageBox = new MessageBox
                {
                    Title = LocalizationHelper.GetString("Error"),
                    Content = $"タグの削除に失敗しました: {ex.Message}",
                    PrimaryButtonText = "OK"
                };
                await errorMessageBox.ShowCenteredAsync();
            }
        }

        /// <summary>
        /// タグを新規作成します
        /// </summary>
        [RelayCommand]
        private async Task CreateTagAsync()
        {
            if (TagCreationFlow.Create(TagCreationFlow.ActiveOwner()) != null)
            {
                // タグ一覧を再読み込み
                await LoadTagsAsync();
            }
        }

        /// <summary>
        /// タグ設定済みファイル一覧を表示します
        /// </summary>
        [RelayCommand]
        private void ShowTaggedFiles()
        {
            var dialog = new TaggedFilesListDialog();
            dialog.ShowDialog();
        }

        #endregion
    }

    /// <summary>
    /// タグアイテムのViewModel
    /// </summary>
    public partial class TagItemViewModel : ObservableObject
    {
        /// <summary>
        /// タグキー（tag_keys.key）
        /// </summary>
        [ObservableProperty]
        private string _key = string.Empty;

        /// <summary>
        /// 表示名
        /// </summary>
        [ObservableProperty]
        private string _displayName = string.Empty;

        /// <summary>
        /// 色（#RRGGBB形式）
        /// </summary>
        [ObservableProperty]
        private string _color = string.Empty;

        /// <summary>
        /// 表示順
        /// </summary>
        [ObservableProperty]
        private int _sortOrder;

        /// <summary>
        /// システムタグかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isSystem;
    }
}
