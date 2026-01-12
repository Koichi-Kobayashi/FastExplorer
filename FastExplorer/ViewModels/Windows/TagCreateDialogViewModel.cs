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
    /// タグ作成ダイアログのViewModel
    /// </summary>
    public partial class TagCreateDialogViewModel : ObservableObject
    {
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
        private string _color = "#3B82F6";

        /// <summary>
        /// 選択された色（Color型）
        /// </summary>
        [ObservableProperty]
        private Color _selectedColor;

        /// <summary>
        /// 表示順
        /// </summary>
        [ObservableProperty]
        private int _sortOrder = 100;

        public TagCreateDialogViewModel()
        {
            _selectedColor = System.Windows.Media.Color.FromRgb(0x3B, 0x82, 0xF6);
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

                await TagKeysRepository.CreateTagKeyAsync(
                    conn,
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

        #endregion
    }
}
