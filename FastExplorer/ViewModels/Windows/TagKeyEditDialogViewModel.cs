using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// タグキー編集ダイアログのViewModel
    /// </summary>
    public partial class TagKeyEditDialogViewModel : ObservableObject
    {
        private readonly string _key;
        private bool _isUpdatingColor = false;
        private readonly TagDatabaseService _database;
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(CanSubmit))]
        private bool _isSaving;
        public bool CanSubmit => !IsSaving;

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
        public TagKeyEditDialogViewModel(string key, string displayName, string color, int sortOrder, TagDatabaseService? database = null)
        {
            _database = database ?? new();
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
            if (IsSaving || string.IsNullOrWhiteSpace(DisplayName) || string.IsNullOrWhiteSpace(Color)) return false;
            var name = DisplayName;
            var color = Color;
            var order = SortOrder;
            IsSaving = true;
            try
            {
                bool saved = await _database.WriteAsync(async (conn, ct) =>
                {
                    await TagKeysRepository.UpdateTagKeyAsync(conn, _key, name, color, order, null, ct);
                }, cancellationToken);
                if (saved) TagChangeNotifier.NotifyTagsChanged(new[] { _key });
                return saved;
            }
            catch { return false; }
            finally { IsSaving = false; }
        }

        /// <summary>
        /// タグを削除します
        /// </summary>
        public async Task<bool> DeleteAsync(CancellationToken cancellationToken = default)
        {
            if (IsSaving) return false;
            IsSaving = true;
            try
            {
                bool deleted = await _database.WriteAsync(async (conn, ct) =>
                {
                    await TagKeysRepository.DeleteTagKeyAsync(conn, _key, null, ct);
                }, cancellationToken);
                if (deleted) TagChangeNotifier.NotifyTagsChanged(new[] { _key });
                return deleted;
            }
            catch (InvalidOperationException ex) when (!cancellationToken.IsCancellationRequested)
            {
                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("Error", "エラー"),
                    Content = ex.Message,
                    PrimaryButtonText = LocalizationHelper.GetString("OK", "OK")
                };
                await messageBox.ShowCenteredAsync();
                return false;
            }
            catch { return false; }
            finally { IsSaving = false; }
        }

        #endregion
    }
}
