using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Services;
using Microsoft.Data.Sqlite;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// タグキー編集ダイアログのViewModel
    /// </summary>
    public partial class TagKeyEditDialogViewModel : ObservableObject
    {
        private readonly string _key;
        private bool _isUpdatingColor = false;

        #region プロパティ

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
        /// 選択された色（Color型）
        /// </summary>
        [ObservableProperty]
        private Color _selectedColor = Colors.White;

        /// <summary>
        /// 表示順
        /// </summary>
        [ObservableProperty]
        private int _sortOrder;

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="TagKeyEditDialogViewModel"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="key">タグキー</param>
        /// <param name="displayName">表示名</param>
        /// <param name="color">色</param>
        /// <param name="sortOrder">表示順</param>
        public TagKeyEditDialogViewModel(string key, string displayName, string color, int sortOrder)
        {
            _key = key;
            DisplayName = displayName;
            Color = color;
            SortOrder = sortOrder;
            
            // 初期色を設定
            if (FastColorConverter.TryParseHexColor(color, out var initialColor))
            {
                _isUpdatingColor = true;
                SelectedColor = initialColor;
                _isUpdatingColor = false;
            }
        }

        partial void OnColorChanged(string value)
        {
            if (_isUpdatingColor) return;
            
            if (FastColorConverter.TryParseHexColor(value, out var color))
            {
                _isUpdatingColor = true;
                SelectedColor = color;
                _isUpdatingColor = false;
            }
        }

        partial void OnSelectedColorChanged(Color value)
        {
            if (_isUpdatingColor) return;
            
            var hex = value.ToHex();
            if (Color != hex)
            {
                _isUpdatingColor = true;
                Color = hex;
                _isUpdatingColor = false;
            }
        }

        #endregion

        #region メソッド

        /// <summary>
        /// タグを保存します
        /// </summary>
        public async Task<bool> SaveAsync(CancellationToken cancellationToken = default)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(DisplayName))
                {
                    return false;
                }

                if (string.IsNullOrWhiteSpace(Color))
                {
                    return false;
                }

                var dbPath = DbInitializer.GetDbPath();
                if (!System.IO.File.Exists(dbPath))
                {
                    return false;
                }

                await using var conn = new SqliteConnection($"Data Source={dbPath}");
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);

                await TagKeysRepository.UpdateTagKeyAsync(
                    conn,
                    _key,
                    DisplayName,
                    Color,
                    SortOrder,
                    null,
                    cancellationToken).ConfigureAwait(false);

                // ナビゲーション等へタグ変更を通知
                TagChangeNotifier.NotifyTagsChanged();

                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        /// <summary>
        /// タグを削除します
        /// </summary>
        public async Task<bool> DeleteAsync(CancellationToken cancellationToken = default)
        {
            try
            {
                var dbPath = DbInitializer.GetDbPath();
                if (!System.IO.File.Exists(dbPath))
                {
                    return false;
                }

                await using var conn = new SqliteConnection($"Data Source={dbPath}");
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);

                // パスに設定されているかチェック
                var hasAssignments = await TagKeysRepository.CheckTagHasAssignmentsAsync(conn, _key, null, cancellationToken).ConfigureAwait(false);
                if (hasAssignments)
                {
                    var messageBox = new Wpf.Ui.Controls.MessageBox
                    {
                        Title = LocalizationHelper.GetString("Error", "エラー"),
                        Content = LocalizationHelper.GetString("TagDeleteNotAllowed", "このタグはパスに設定されているため削除できません。"),
                        PrimaryButtonText = LocalizationHelper.GetString("OK", "OK")
                    };
                    await messageBox.ShowDialogAsync();
                    return false;
                }

                // タグを削除
                await TagKeysRepository.DeleteTagKeyAsync(conn, _key, null, cancellationToken).ConfigureAwait(false);

                // ナビゲーション等へタグ変更を通知
                TagChangeNotifier.NotifyTagsChanged();

                return true;
            }
            catch (InvalidOperationException ex)
            {
                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("Error", "エラー"),
                    Content = ex.Message,
                    PrimaryButtonText = LocalizationHelper.GetString("OK", "OK")
                };
                await messageBox.ShowDialogAsync();
                return false;
            }
            catch (Exception)
            {
                return false;
            }
        }

        #endregion
    }
}
