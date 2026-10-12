using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// タグ作成ダイアログのViewModel
    /// </summary>
    public partial class TagCreateDialogViewModel : ObservableObject
    {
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

        public TagCreateDialogViewModel(TagDatabaseService? database = null)
        {
            _database = database ?? new();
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
            if (IsSaving || string.IsNullOrWhiteSpace(DisplayName) || string.IsNullOrWhiteSpace(Color)) return false;
            var name = DisplayName;
            var color = Color;
            var order = SortOrder;
            IsSaving = true;
            try
            {
                bool saved = await _database.WriteAsync(async (conn, ct) =>
                {
                    await TagKeysRepository.CreateTagKeyAsync(conn, name, color, order, null, ct);
                }, cancellationToken);
                if (saved) TagChangeNotifier.NotifyTagsChanged();
                return saved;
            }
            catch { return false; }
            finally { IsSaving = false; }
        }

        #endregion
    }
}
