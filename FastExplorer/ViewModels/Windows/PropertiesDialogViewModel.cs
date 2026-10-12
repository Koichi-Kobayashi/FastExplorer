using System;
using System.Collections.ObjectModel;
using System.IO;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Threading.Tasks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// プロパティダイアログのViewModel
    /// </summary>
    public partial class PropertiesDialogViewModel : ObservableObject
    {
        private readonly string _itemPath;
        private readonly bool _isDirectory;
        private readonly FileIdentity? _itemIdentity;
        private readonly FileLocation? _originalLocation;
        private readonly bool _hasParent;

        #region プロパティ

        /// <summary>
        /// アイテム名
        /// </summary>
        [ObservableProperty]
        private string _itemName = string.Empty;

        /// <summary>
        /// アイテムの種類（ファイルまたはフォルダー）
        /// </summary>
        [ObservableProperty]
        private string _itemType = string.Empty;

        /// <summary>
        /// アイテムの場所（パス）
        /// </summary>
        [ObservableProperty]
        private string _itemLocation = string.Empty;

        /// <summary>
        /// ファイルサイズ（バイト単位）
        /// </summary>
        [ObservableProperty]
        private long _fileSize;

        /// <summary>
        /// フォーマット済みのファイルサイズ
        /// </summary>
        [ObservableProperty]
        private string _formattedFileSize = string.Empty;

        /// <summary>
        /// 読み取り専用かどうか
        /// </summary>
        [ObservableProperty]
        private bool _isReadOnly;

        /// <summary>
        /// 隠しファイルかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isHidden;

        /// <summary>
        /// システムファイルかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isSystem;

        /// <summary>
        /// アーカイブ属性かどうか
        /// </summary>
        [ObservableProperty]
        private bool _isArchive;

        /// <summary>
        /// 作成日時
        /// </summary>
        [ObservableProperty]
        private DateTime _creationTime;

        /// <summary>
        /// 変更日時
        /// </summary>
        [ObservableProperty]
        private DateTime _lastWriteTime;

        /// <summary>
        /// アクセス日時
        /// </summary>
        [ObservableProperty]
        private DateTime _lastAccessTime;

        /// <summary>
        /// セキュリティ情報（アクセス権限のリスト）
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<SecurityInfo> _securityInfo = new();

        /// <summary>
        /// エラーメッセージ
        /// </summary>
        [ObservableProperty]
        private string _errorMessage = string.Empty;

        #endregion

        #region コンストラクタ

        /// <summary>ファイル情報・アクセス権の取得を画面スレッドの外で完了します。</summary>
        public static Task<PropertiesDialogViewModel> LoadAsync(string itemPath)
            => Task.Run(() => new PropertiesDialogViewModel(itemPath));

        /// <summary>
        /// <see cref="PropertiesDialogViewModel"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="itemPath">アイテムのパス</param>
        public PropertiesDialogViewModel(string itemPath)
        {
            _itemPath = Path.GetFullPath(itemPath ?? throw new ArgumentNullException(nameof(itemPath)));
            _isDirectory = Directory.Exists(_itemPath);
            _itemIdentity = FileIdentity.Capture(_itemPath);
            _originalLocation = FileLocation.CaptureParents(_itemPath);
            _hasParent = Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(_itemPath)) != null;
            
            LoadProperties();
        }

        #endregion

        #region メソッド

        /// <summary>
        /// プロパティを読み込みます
        /// </summary>
        private void LoadProperties()
        {
            try
            {
                if (_isDirectory)
                {
                    var dirInfo = new DirectoryInfo(_itemPath);
                    ItemName = dirInfo.Name;
                    ItemType = LocalizationHelper.GetString("Folder", "フォルダー");
                    ItemLocation = dirInfo.Parent?.FullName ?? string.Empty;
                    FileSize = 0;
                    FormattedFileSize = LocalizationHelper.GetString("FolderSize", "<フォルダー>");
                    
                    var attributes = dirInfo.Attributes;
                    IsReadOnly = (attributes & FileAttributes.ReadOnly) != 0;
                    IsHidden = (attributes & FileAttributes.Hidden) != 0;
                    IsSystem = (attributes & FileAttributes.System) != 0;
                    IsArchive = (attributes & FileAttributes.Archive) != 0;
                    
                    CreationTime = dirInfo.CreationTime;
                    LastWriteTime = dirInfo.LastWriteTime;
                    LastAccessTime = dirInfo.LastAccessTime;
                }
                else
                {
                    var fileInfo = new FileInfo(_itemPath);
                    ItemName = fileInfo.Name;
                    ItemType = LocalizationHelper.GetString("File", "ファイル");
                    ItemLocation = fileInfo.DirectoryName ?? string.Empty;
                    FileSize = fileInfo.Length;
                    FormattedFileSize = FormatFileSize(fileInfo.Length);
                    
                    var attributes = fileInfo.Attributes;
                    IsReadOnly = (attributes & FileAttributes.ReadOnly) != 0;
                    IsHidden = (attributes & FileAttributes.Hidden) != 0;
                    IsSystem = (attributes & FileAttributes.System) != 0;
                    IsArchive = (attributes & FileAttributes.Archive) != 0;
                    
                    CreationTime = fileInfo.CreationTime;
                    LastWriteTime = fileInfo.LastWriteTime;
                    LastAccessTime = fileInfo.LastAccessTime;
                }
                
                LoadSecurityInfo();
            }
            catch (Exception ex)
            {
                ErrorMessage = ex.Message;
            }
        }

        /// <summary>
        /// セキュリティ情報を読み込みます
        /// </summary>
        private void LoadSecurityInfo()
        {
            try
            {
                SecurityInfo.Clear();
                
                if (_isDirectory)
                {
                    var dirInfo = new DirectoryInfo(_itemPath);
                    var dirSecurity = dirInfo.GetAccessControl();
                    LoadAccessRules(dirSecurity.GetAccessRules(true, true, typeof(SecurityIdentifier)));
                }
                else
                {
                    var fileInfo = new FileInfo(_itemPath);
                    var fileSecurity = fileInfo.GetAccessControl();
                    LoadAccessRules(fileSecurity.GetAccessRules(true, true, typeof(SecurityIdentifier)));
                }
            }
            catch (Exception ex)
            {
                ErrorMessage = string.Format(LocalizationHelper.GetString("SecurityLoadError", "セキュリティ情報の読み込みに失敗しました: {0}"), ex.Message);
            }
        }

        /// <summary>
        /// アクセスルールを読み込みます
        /// </summary>
        private void LoadAccessRules(System.Security.AccessControl.AuthorizationRuleCollection rules)
        {
            foreach (FileSystemAccessRule rule in rules)
            {
                try
                {
                    string identityName;
                    if (rule.IdentityReference is NTAccount ntAccount)
                    {
                        identityName = ntAccount.ToString();
                    }
                    else if (rule.IdentityReference is SecurityIdentifier sid)
                    {
                        try
                        {
                            identityName = sid.Translate(typeof(NTAccount)).ToString();
                        }
                        catch
                        {
                            identityName = sid.ToString();
                        }
                    }
                    else
                    {
                        identityName = rule.IdentityReference.ToString();
                    }
                    
                    var rights = rule.FileSystemRights.ToString();
                    var accessControlType = rule.AccessControlType == AccessControlType.Allow 
                        ? LocalizationHelper.GetString("Allow", "許可") 
                        : LocalizationHelper.GetString("Deny", "拒否");
                    
                    SecurityInfo.Add(new SecurityInfo
                    {
                        Identity = identityName,
                        Rights = rights,
                        AccessControlType = accessControlType
                    });
                }
                catch
                {
                    // 個別のルールの読み込みに失敗した場合はスキップ
                }
            }
        }

        /// <summary>
        /// ファイルサイズをフォーマットします
        /// </summary>
        private static string FormatFileSize(long bytes)
        {
            const string B = "B";
            const string KB = "KB";
            const string MB = "MB";
            const string GB = "GB";
            const string TB = "TB";
            
            double len = bytes;
            int order = 0;
            while (len >= 1024 && order < 4)
            {
                order++;
                len = len / 1024;
            }
            
            string unit = order switch
            {
                0 => B,
                1 => KB,
                2 => MB,
                3 => GB,
                4 => TB,
                _ => B
            };
            
            if (len >= 100)
                return $"{len:F0} {unit}";
            else if (len >= 10)
                return $"{len:F1} {unit}";
            else
                return $"{len:F2} {unit}";
        }

        /// <summary>
        /// 属性を保存します
        /// </summary>
        [RelayCommand]
        private async Task SaveAttributes()
        {
            // 編集値は画面側で確定し、保存中の変更を別スレッドから参照しない。
            FileAttributes requested = 0;
            if (IsReadOnly) requested |= FileAttributes.ReadOnly;
            if (IsHidden) requested |= FileAttributes.Hidden;
            if (IsSystem) requested |= FileAttributes.System;
            if (IsArchive) requested |= FileAttributes.Archive;
            try
            {
                await BackgroundFileWork.Run(() => { SaveAttributesCore(requested); return true; });
                ErrorMessage = string.Empty;
            }
            catch (Exception ex)
            {
                ErrorMessage = string.Format(LocalizationHelper.GetString("AttributeSaveError", "属性の保存に失敗しました: {0}"), ex.Message);
            }
        }

        private void SaveAttributesCore(FileAttributes requested)
        {
            // Hold the selected entry against replacement while checking and updating it.
            // Write through this handle rather than reopening the possibly reused path.
            const uint readWriteAttributes = 0x180, shareReadWrite = 3, openExisting = 3;
            const uint backupSemantics = 0x02000000, openReparsePoint = 0x00200000;
            using var handle = OpenAttributeTarget(FileIdentity.NativePath(_itemPath), readWriteAttributes,
                shareReadWrite, IntPtr.Zero, openExisting, backupSemantics | openReparsePoint, IntPtr.Zero);
            if (handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error());
            if (_itemIdentity == null || FileIdentity.CaptureHandle(handle) != _itemIdentity ||
                (_hasParent && _originalLocation is not { IsCurrent: true }))
                throw new IOException("対象が変更されたため保存できません。プロパティを開き直してください。");

            // 画面で編集できる属性だけを更新し、その他の属性は保存時の状態を保持する。
            const FileAttributes editableAttributes = FileAttributes.ReadOnly | FileAttributes.Hidden |
                FileAttributes.System | FileAttributes.Archive;
            FileAttributes attributes = File.GetAttributes(handle) & ~(editableAttributes | FileAttributes.Normal);

            attributes |= requested;

            if (attributes == 0)
                attributes = FileAttributes.Normal;

            File.SetAttributes(handle, attributes);

        }

        #endregion

        [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle OpenAttributeTarget(string name, uint access, uint share,
            IntPtr security, uint creation, uint flags, IntPtr template);
    }

    /// <summary>
    /// セキュリティ情報を表すクラス
    /// </summary>
    public class SecurityInfo
    {
        public string Identity { get; set; } = string.Empty;
        public string Rights { get; set; } = string.Empty;
        public string AccessControlType { get; set; } = string.Empty;
    }
}

