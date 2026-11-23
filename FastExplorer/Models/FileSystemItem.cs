using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using Cysharp.Text;
using FastExplorer.Helpers;
using FastExplorer.Services;

namespace FastExplorer.Models
{
    /// <summary>
    /// ファイルシステムのアイテム（ファイルまたはディレクトリ）を表すクラス
    /// </summary>
    public class FileSystemItem : INotifyPropertyChanged
    {
        public FileSystemItemKind Kind { get; set; }
        public bool IsNetworkResource => Kind != FileSystemItemKind.FileSystem;
        public NetworkDeviceCategory NetworkCategory { get; set; }
        public string NetworkCategoryLabel => NetworkDeviceCategories.Label(NetworkCategory);
        public string? ShellParsingName { get; set; }
        private string _name = string.Empty;
        private string? _pendingRenameName;
        private string _fullPath = string.Empty;
        private string _extension = string.Empty;
        private long _size;
        private bool _isSizeResolved;
        private DateTime _lastModified;
        private DateTime _dateCreated;
        private bool _isDirectory;
        private FileAttributes _attributes;
        internal bool HasCachedSize => _isSizeResolved;
        public FileSystemItem IconItem => this;
        private CloudStatusResult? _cloudStatus;
        public CloudStatusResult? CloudStatus
        {
            get => _cloudStatus;
            internal set { if (_cloudStatus == value) return; _cloudStatus = value; OnPropertyChanged(nameof(CloudStatus)); }
        }

        /// <summary>
        /// アイテムの名前を取得または設定します
        /// </summary>
        public string Name
        {
            get => _name;
            set
            {
                if (_name != value)
                {
                    _name = value;
                    OnPropertyChanged(nameof(Name));
                    OnPropertyChanged(nameof(VisibleName));
                    OnPropertyChanged(nameof(DisplayName));
                }
            }
        }

        // Keep the submitted name visible while the rename is pending. File
        // operations, sorting and filtering still use the confirmed Name and FullPath.
        public string VisibleName => _pendingRenameName ?? Name;

        internal void SetPendingRenameName(string? name)
        {
            if (_pendingRenameName == name) return;
            _pendingRenameName = name;
            OnPropertyChanged(nameof(VisibleName));
        }

        /// <summary>
        /// アイテムの完全なパスを取得または設定します
        /// </summary>
        public string FullPath
        {
            get => _fullPath;
            set
            {
                if (_fullPath == value) return;
                _fullPath = value;
                CloudStatus = null;
                _isSizeResolved = false;
                _cachedFormattedSize = null;
                OnPropertyChanged(nameof(FullPath));
                OnPropertyChanged(nameof(IconItem));
                OnPropertyChanged(nameof(Size));
                OnPropertyChanged(nameof(FormattedSize));
            }
        }

        internal bool HasSameSnapshot(FileSystemItem source) =>
            _name == source._name && _fullPath == source._fullPath &&
            (!source._isSizeResolved || (_isSizeResolved && _size == source._size)) &&
            _extension == source._extension && _lastModified == source._lastModified &&
            _dateCreated == source._dateCreated && _isDirectory == source._isDirectory &&
            _attributes == source._attributes && Kind == source.Kind && NetworkCategory == source.NetworkCategory &&
            ShellParsingName == source.ShellParsingName && OriginalPath == source.OriginalPath &&
            DeletedDate == source.DeletedDate && DeletedDateText == source.DeletedDateText &&
            Equals(RecycleBinShellItem, source.RecycleBinShellItem) && TagsText == source.TagsText &&
            (ReferenceEquals(Tags, source.Tags) || Tags.Count == source.Tags.Count &&
                Tags.Zip(source.Tags).All(pair => pair.First.Key == pair.Second.Key &&
                    pair.First.DisplayName == pair.Second.DisplayName &&
                    (ReferenceEquals(pair.First.Brush, pair.Second.Brush) ||
                        pair.First.Brush is System.Windows.Media.SolidColorBrush first &&
                        pair.Second.Brush is System.Windows.Media.SolidColorBrush second && first.Color == second.Color)));

        internal void RefreshFrom(FileSystemItem source)
        {
            _cloudStatus = null;
            _name = source._name;
            _fullPath = source._fullPath;
            _size = source._size;
            _isSizeResolved = source._isSizeResolved;
            _extension = source._extension;
            _lastModified = source.LastModified;
            _dateCreated = source.DateCreated;
            _isDirectory = source.IsDirectory;
            Kind = source.Kind;
            NetworkCategory = source.NetworkCategory;
            ShellParsingName = source.ShellParsingName;
            _attributes = source.Attributes;
            TagsText = source.TagsText;
            Tags = source.Tags;
            OriginalPath = source.OriginalPath;
            DeletedDate = source.DeletedDate;
            DeletedDateText = source.DeletedDateText;
            RecycleBinShellItem = source.RecycleBinShellItem;
            _cachedFormattedSize = null;
            _cachedFormattedDate = null;
            OnPropertyChanged(string.Empty);
        }

        // Rename keeps the same file contents. Install worker metadata before notifying WPF;
        // resetting FullPath's size cache here would synchronously probe OneDrive from Size.
        internal void ApplyRename(string path, long? size, bool updateName = true)
        {
            _fullPath = path;
            if (updateName)
            {
                _name = Path.GetFileName(path);
                if (!IsDirectory) _extension = Path.GetExtension(path);
            }
            if (size.HasValue) _size = size.Value;
            _isSizeResolved = true; // Keep the last known size if the metadata refresh failed.
            _cachedFormattedSize = null;
            _cloudStatus = null;
            OnPropertyChanged(string.Empty);
        }

        internal void RefreshDateDisplay()
        {
            _cachedFormattedDate = null;
            OnPropertyChanged(nameof(FormattedDate));
            OnPropertyChanged(nameof(FormattedDeletedDate));
        }

        internal void RefreshTagsDisplay()
        {
            OnPropertyChanged(nameof(TagsText));
            OnPropertyChanged(nameof(Tags));
        }

        /// <summary>
        /// ファイルの拡張子を取得または設定します（ディレクトリの場合は空文字列）
        /// </summary>
        public string Extension
        {
            get => _extension;
            set
            {
                if (_extension == value) return;
                _extension = value;
                OnPropertyChanged(nameof(Extension));
                OnPropertyChanged(nameof(IconItem));
            }
        }

        /// <summary>
        /// ファイルサイズ（バイト単位）を取得または設定します
        /// </summary>
        public long Size
        {
            get
            {
                if (IsNetworkResource) return 0;
                if (!_isSizeResolved && !IsNetworkResource && !IsDirectory && !string.IsNullOrEmpty(FullPath))
                {
                    try
                    {
                        _size = new FileInfo(FullPath).Length;
                    }
                    catch
                    {
                        _size = 0;
                    }
                    _isSizeResolved = true;
                }

                return _size;
            }
            set
            {
                bool changed = !_isSizeResolved || _size != value;
                _size = value;
                _isSizeResolved = true;
                if (changed)
                {
                    OnPropertyChanged(nameof(Size));
                    OnPropertyChanged(nameof(FormattedSize));
                }
            }
        }

        /// <summary>
        /// 最終更新日時を取得または設定します
        /// </summary>
        public DateTime LastModified
        {
            get => _lastModified;
            set
            {
                if (_lastModified == value) return;
                _lastModified = value;
                _cachedFormattedDate = null;
                OnPropertyChanged(nameof(LastModified));
                OnPropertyChanged(nameof(FormattedDate));
                OnPropertyChanged(nameof(FormattedModifiedDateOnly));
                OnPropertyChanged(nameof(FormattedModifiedTimestamp));
            }
        }

        /// <summary>
        /// 作成日時。並べ替え時に表示スレッドからファイルへ再アクセスしない。
        /// </summary>
        public DateTime DateCreated
        {
            get => _dateCreated;
            set
            {
                if (_dateCreated == value) return;
                _dateCreated = value;
                OnPropertyChanged(nameof(DateCreated));
            }
        }

        /// <summary>ディレクトリかどうかを示す値を取得または設定します。</summary>
        public bool IsDirectory
        {
            get => _isDirectory;
            set
            {
                if (_isDirectory == value) return;
                _isDirectory = value;
                _cachedFormattedSize = null;
                OnPropertyChanged(nameof(IsDirectory));
                OnPropertyChanged(nameof(IconItem));
                OnPropertyChanged(nameof(DisplayName));
                OnPropertyChanged(nameof(FormattedSize));
            }
        }

        /// <summary>
        /// ファイル属性を取得または設定します
        /// </summary>
        public FileAttributes Attributes
        {
            get => _attributes;
            set
            {
                if (_attributes == value) return;
                _attributes = value;
                OnPropertyChanged(nameof(Attributes));
                OnPropertyChanged(nameof(IsHidden));
            }
        }

        /// <summary>
        /// 隠しファイル/フォルダかどうか
        /// </summary>
        public bool IsHidden => (Attributes & FileAttributes.Hidden) != 0;

        /// <summary>
        /// タグ表示文字列を取得または設定します（例: "Home, Work"）
        /// </summary>
        public string TagsText { get; set; } = string.Empty;

        /// <summary>
        /// ごみ箱アイテムの元の場所を取得または設定します
        /// </summary>
        public string OriginalPath { get; set; } = string.Empty;

        /// <summary>
        /// ごみ箱アイテムの削除日時を取得または設定します
        /// </summary>
        public DateTime DeletedDate { get; set; }

        /// <summary>
        /// ごみ箱アイテムの削除日時（表示用テキスト）を取得または設定します
        /// </summary>
        public string DeletedDateText { get; set; } = string.Empty;

        /// <summary>
        /// ごみ箱のShell FolderItem（ドラッグ＆ドロップ用）
        /// </summary>
        public object? RecycleBinShellItem { get; set; }

        /// <summary>
        /// タグ表示用バッジ一覧（アイコン表示用）
        /// </summary>
        public IReadOnlyList<TagBadge> Tags { get; set; } = Array.Empty<TagBadge>();

        // キャッシュ用フィールド（ListView表示の高速化）
        private string? _cachedFormattedSize;
        private string? _cachedFormattedDate;
        private long _cachedSize = -1;
        private DateTime _cachedLastModified = DateTime.MinValue;
        private DateFormatType _cachedDateFormat = DateFormatType.App;
        private string? _cachedDateLanguage;
        private long _cachedDateTimestamp;

        /// <summary>
        /// 表示用の名前を取得します（ディレクトリの場合は名前、ファイルの場合は拡張子を除いた名前）
        /// </summary>
        public string DisplayName
        {
            get
            {
                var name = IsDirectory ? Name : Path.GetFileNameWithoutExtension(Name);
                return string.IsNullOrEmpty(name) ? Name : name;
            }
        }

        /// <summary>
        /// フォーマット済みのサイズ文字列を取得します（ディレクトリの場合は"&lt;DIR&gt;"）
        /// </summary>
        public string FormattedSize
        {
            get
            {
                if (IsNetworkResource) return string.Empty;
                if (IsDirectory) return "<DIR>";

                long bytes = Size;
                if (_cachedFormattedSize != null && _cachedSize == bytes)
                {
                    return _cachedFormattedSize;
                }

                // サイズ列は 1024 バイト単位で切り上げる。加算してから除算すると long の上限付近であふれる。
                long kilobytes = bytes / 1024 + (bytes % 1024 > 0 ? 1 : 0);
                _cachedFormattedSize = kilobytes.ToString("N0", CultureInfo.CurrentCulture) + " KB";
                _cachedSize = bytes;
                return _cachedFormattedSize;
            }
        }

        /// <summary>
        /// フォーマット済みの日時文字列を取得します（現在の日付形式設定に基づく）
        /// </summary>
        public string FormattedDate
        {
            get
            {
                if (IsNetworkResource) return string.Empty;
                // キャッシュが有効な場合はキャッシュを返す（ListView表示の高速化）
                // 日付形式が変更された場合も再計算が必要
                var currentDateFormat = DateFormatHelper.CurrentDateFormat;
                var language = LocalizationHelper.CurrentLanguageCode;
                long now = Environment.TickCount64;
                if (_cachedFormattedDate != null && _cachedLastModified == LastModified && _cachedDateFormat == currentDateFormat &&
                    _cachedDateLanguage == language && (currentDateFormat != DateFormatType.App || now - _cachedDateTimestamp < 1000))
                {
                    return _cachedFormattedDate;
                }
                
                _cachedFormattedDate = DateFormatHelper.FormatDate(LastModified);
                _cachedLastModified = LastModified;
                _cachedDateFormat = currentDateFormat;
                _cachedDateLanguage = language;
                _cachedDateTimestamp = now;
                return _cachedFormattedDate;
            }
        }

        public string FormattedModifiedDateOnly => IsNetworkResource ? string.Empty :
            (LastModified.Kind == DateTimeKind.Utc ? LastModified.ToLocalTime() : LastModified)
            .ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);

        public string? FormattedModifiedTimestamp => IsNetworkResource ? null :
            DateFormatHelper.FormatDate(LastModified, DateFormatType.Universal);

        /// <summary>
        /// 削除日時の表示文字列を取得します（ごみ箱用）
        /// </summary>
        public string FormattedDeletedDate
        {
            get
            {
                if (DeletedDate == DateTime.MinValue)
                {
                    return string.Empty;
                }
                return DateFormatHelper.FormatDate(DeletedDate);
            }
        }

        /// <summary>
        /// バイト数を人間が読みやすい形式（B, KB, MB, GB, TB）に変換します
        /// </summary>
        /// <param name="bytes">変換するバイト数</param>
        /// <returns>フォーマット済みのサイズ文字列</returns>
        internal static string FormatFileSize(double bytes)
        {
            // 定数配列を静的フィールドに移動してメモリ割り当てを削減
            const string B = "B";
            const string KB = "KB";
            const string MB = "MB";
            const string GB = "GB";
            const string TB = "TB";
            
            double len = bytes;
            int order = 0;
            while (len >= 1024 && order < 4) // sizes.Length - 1 = 4
            {
                order++;
                len = len / 1024;
            }
            
            // 文字列補間を最適化（ToString()の呼び出しを削減）
            string unit = order switch
            {
                0 => B,
                1 => KB,
                2 => MB,
                3 => GB,
                4 => TB,
                _ => B
            };
            
            // 数値のフォーマットを最適化（ZString.Formatを使用してボクシングを回避）
            if (len >= 100)
                return ZString.Format("{0:F0} {1}", len, unit);
            else if (len >= 10)
                return ZString.Format("{0:F1} {1}", len, unit);
            else
                return ZString.Format("{0:F2} {1}", len, unit);
        }

        /// <inheritdoc />
        public event PropertyChangedEventHandler? PropertyChanged;

        /// <summary>
        /// PropertyChangedイベントを発生させます
        /// </summary>
        protected void OnPropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}
