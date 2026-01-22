using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading;
using ComIDataObject = System.Runtime.InteropServices.ComTypes.IDataObject;
using WpfDataObject = System.Windows.DataObject;

namespace FastExplorer.Services
{
    /// <summary>
    /// ゴミ箱操作を提供するサービス
    /// </summary>
    public class RecycleBinService
    {
        private static readonly Guid IID_IShellFolder = new("000214E6-0000-0000-C000-000000000046");
        private static readonly Guid IID_IDataObject = new("0000010E-0000-0000-C000-000000000046");

        // Shell32 COM定数
        private const int CSIDL_BITBUCKET = 0x000a; // ゴミ箱

        /// <summary>
        /// ゴミ箱からファイルを復元します
        /// </summary>
        /// <param name="originalPath">元のパス</param>
        /// <param name="deletedAt">削除時刻（オプション、最新のアイテムを検索するために使用）</param>
        /// <returns>復元に成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool RestoreFromRecycleBin(string originalPath, DateTime? deletedAt = null)
        {
            // COM方式を使用（より確実）
            return RestoreFromRecycleBinUsingCOM(originalPath, deletedAt);
        }

        /// <summary>
        /// ゴミ箱からアイテムを完全削除します
        /// </summary>
        /// <param name="originalPath">元のパス</param>
        /// <param name="deletedAt">削除時刻（オプション、最新のアイテムを検索するために使用）</param>
        /// <returns>削除に成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool DeleteFromRecycleBin(string originalPath, DateTime? deletedAt = null)
        {
            return DeleteFromRecycleBinUsingCOM(originalPath, deletedAt);
        }

        /// <summary>
        /// COM方式でゴミ箱からファイルを復元します（フォールバック用）
        /// </summary>
        /// <param name="originalPath">元のパス</param>
        /// <param name="deletedAt">削除時刻（オプション、最新のアイテムを検索するために使用）</param>
        /// <returns>復元に成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool RestoreFromRecycleBinUsingCOM(string originalPath, DateTime? deletedAt = null)
        {
            if (string.IsNullOrEmpty(originalPath))
                return false;

            object? shell = null;
            object? recycleBin = null;
            object? items = null;

            try
            {
                // Shell32 COMを使用してゴミ箱から復元
                Type? shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null)
                    return false;

                shell = Activator.CreateInstance(shellType);
                if (shell == null)
                    return false;

                // dynamicにキャストして使用
                dynamic dynamicShell = shell;

                // ゴミ箱フォルダーを取得
                try
                {
                    recycleBin = dynamicShell.NameSpace(CSIDL_BITBUCKET);
                }
                catch
                {
                    return false;
                }

                if (recycleBin == null)
                    return false;

                var dynamicRecycleBin = recycleBin;

                // ゴミ箱内のアイテムを取得
                items = TryInvokeMember(dynamicRecycleBin, "Items", BindingFlags.InvokeMethod, null);
                if (items == null)
                    return false;

                if (items == null)
                    return false;

                var itemsCollection = items;
                int count = TryGetPropertyInt(itemsCollection, "Count");
                if (count <= 0)
                    return false;

                string fileName = Path.GetFileName(originalPath);
                string? originalDirectory = Path.GetDirectoryName(originalPath);

                bool IsRestored()
                {
                    return File.Exists(originalPath) || Directory.Exists(originalPath);
                }

                bool TryRestoreItem(object dynamicItem)
                {
                    // まず Verbs() から復元コマンドを探して実行（ローカライズに強い）
                    try
                    {
                        object? verbsObj = TryInvokeMember(dynamicItem, "Verbs", BindingFlags.InvokeMethod, null);

                        if (verbsObj != null)
                        {
                            int verbCount = TryGetPropertyInt(verbsObj, "Count");

                            for (int j = 0; j < verbCount; j++)
                            {
                                object? verbObj = TryInvokeMember(verbsObj, "Item", BindingFlags.InvokeMethod, new object[] { j });
                                if (verbObj == null) continue;

                                var verbName = SafeToString(TryGetProperty(verbObj, "Name"));
                                if (string.IsNullOrWhiteSpace(verbName)) continue;

                                // & を含むケースがあるので除去して判定
                                var normalized = verbName.Replace("&", string.Empty, StringComparison.OrdinalIgnoreCase);

                                bool isRestoreVerb =
                                    normalized.Contains("復元", StringComparison.OrdinalIgnoreCase) ||
                                    normalized.Contains("元に戻す", StringComparison.OrdinalIgnoreCase) ||
                                    normalized.Contains("戻す", StringComparison.OrdinalIgnoreCase) ||
                                    normalized.Contains("Restore", StringComparison.OrdinalIgnoreCase) ||
                                    normalized.IndexOf("estore", StringComparison.OrdinalIgnoreCase) >= 0;

                                if (!isRestoreVerb) continue;

                                try
                                {
                                    TryInvokeMember(verbObj, "DoIt", BindingFlags.InvokeMethod, null);
                                    // 実際に復元されたか確認（非同期になることがある）
                                    for (int k = 0; k < 10; k++)
                                    {
                                        Thread.Sleep(50);
                                        if (IsRestored()) return true;
                                    }
                                }
                                catch
                                {
                                    // 次の verb を試す
                                }
                            }
                        }
                    }
                    catch
                    {
                        // Verbs 探索自体が失敗する環境もあるため、フォールバックへ
                    }

                    // フォールバック: InvokeVerb をいくつか試す
                    string[] fallbackVerbs = new[] { "Restore", "RESTORE", "復元", "元に戻す", "戻す" };
                    foreach (var v in fallbackVerbs)
                    {
                        try
                        {
                            TryInvokeMember(dynamicItem, "InvokeVerb", BindingFlags.InvokeMethod, new object[] { v });
                            for (int k = 0; k < 10; k++)
                            {
                                Thread.Sleep(50);
                                if (IsRestored()) return true;
                            }
                        }
                        catch
                        {
                            // 次を試す
                        }
                    }

                    return false;
                }

                // COM コレクションの index が 0-based / 1-based どちらでも動くようにする
                bool zeroBased = TryInvokeMember(itemsCollection, "Item", BindingFlags.InvokeMethod, new object[] { 0 }) != null;

                int firstIndex = zeroBased ? 0 : 1;
                int lastExclusive = zeroBased ? count : count + 1;

                var candidates = new List<(int Score, DateTime? DateDeleted, dynamic Item)>();

                for (int i = firstIndex; i < lastExclusive; i++)
                {
                    object? itemObj = TryInvokeMember(itemsCollection, "Item", BindingFlags.InvokeMethod, new object[] { i });
                    if (itemObj == null) continue;

                    object dynamicItem = itemObj;

                    // できるだけ多くの情報を取得してスコアリング
                    var originalLocation = SafeToString(TryGetExtendedProperty(dynamicItem, "System.Recycle.OriginalLocation"));
                    var dateDeleted = TryToDateTime(TryGetExtendedProperty(dynamicItem, "System.Recycle.DateDeleted"));

                    // ゴミ箱内の表示名（環境によっては $Rxxxx になり得るため、プロパティも試す）
                    var itemName =
                        SafeToString(TryGetProperty(dynamicItem, "Name")) ??
                        SafeToString(TryGetExtendedProperty(dynamicItem, "System.ItemNameDisplay")) ??
                        SafeToString(TryGetExtendedProperty(dynamicItem, "System.ItemNameDisplayWithoutExtension"));

                    string? derivedFullPath = null;
                    if (!string.IsNullOrWhiteSpace(originalLocation))
                    {
                        if (LooksLikeFullPath(originalLocation) &&
                            string.Equals(originalLocation, originalPath, StringComparison.OrdinalIgnoreCase))
                        {
                            derivedFullPath = originalLocation;
                        }
                        else if (!string.IsNullOrEmpty(originalDirectory) &&
                                 string.Equals(originalLocation, originalDirectory, StringComparison.OrdinalIgnoreCase))
                        {
                            derivedFullPath = Path.Combine(originalLocation, fileName);
                        }
                        else if (LooksLikeFullPath(originalLocation) &&
                                 string.Equals(Path.GetFileName(originalLocation), fileName, StringComparison.OrdinalIgnoreCase))
                        {
                            // full path っぽいが originalDirectory と一致しない場合でもファイル名一致なら候補にする
                            derivedFullPath = originalLocation;
                        }
                    }

                    int score = 0;

                    bool exactPathMatch =
                        (!string.IsNullOrEmpty(originalLocation) && string.Equals(originalLocation, originalPath, StringComparison.OrdinalIgnoreCase)) ||
                        (!string.IsNullOrEmpty(derivedFullPath) && string.Equals(derivedFullPath, originalPath, StringComparison.OrdinalIgnoreCase));

                    if (exactPathMatch) score += 1000;

                    if (!string.IsNullOrEmpty(itemName) &&
                        string.Equals(itemName, fileName, StringComparison.OrdinalIgnoreCase))
                    {
                        score += 120;
                    }

                    if (!string.IsNullOrEmpty(originalDirectory) &&
                        !string.IsNullOrEmpty(originalLocation) &&
                        string.Equals(originalLocation, originalDirectory, StringComparison.OrdinalIgnoreCase))
                    {
                        score += 60;
                    }

                    if (deletedAt.HasValue && dateDeleted.HasValue)
                    {
                        var minutes = Math.Abs((dateDeleted.Value - deletedAt.Value).TotalMinutes);
                        // 近いほど加点（0分で+80、10分で+0）
                        score += Math.Max(0, 80 - (int)(minutes * 8));
                    }
                    else if (deletedAt.HasValue && !dateDeleted.HasValue)
                    {
                        // 削除日時が取れない環境でも候補から落とし切らない
                        score += 10;
                    }

                    // 何も一致しないものは除外
                    if (score > 0)
                        candidates.Add((score, dateDeleted, dynamicItem));
                }

                if (candidates.Count == 0)
                    return false;

                // 有力順に復元を試す（複数候補がある場合もあるため）
                foreach (var c in candidates
                             .OrderByDescending(x => x.Score)
                             .ThenByDescending(x => x.DateDeleted ?? DateTime.MinValue)
                             .Take(25))
                {
                    if (TryRestoreItem(c.Item))
                        return true;
                }
            }
            catch
            {
                return false;
            }
            finally
            {
                // COMオブジェクトを解放
                try
                {
                    if (items != null && Marshal.IsComObject(items))
                    {
                        Marshal.ReleaseComObject(items);
                    }
                }
                catch { }

                try
                {
                    if (recycleBin != null && Marshal.IsComObject(recycleBin))
                    {
                        Marshal.ReleaseComObject(recycleBin);
                    }
                }
                catch { }

                try
                {
                    if (shell != null && Marshal.IsComObject(shell))
                    {
                        Marshal.ReleaseComObject(shell);
                    }
                }
                catch { }
            }

            return false;
        }

        /// <summary>
        /// COM方式でゴミ箱から削除します
        /// </summary>
        public bool DeleteFromRecycleBinUsingCOM(string originalPath, DateTime? deletedAt = null)
        {
            if (string.IsNullOrEmpty(originalPath))
                return false;

            object? shell = null;
            object? recycleBin = null;
            object? items = null;

            try
            {
                Type? shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null)
                    return false;

                shell = Activator.CreateInstance(shellType);
                if (shell == null)
                    return false;

                dynamic dynamicShell = shell;

                try
                {
                    recycleBin = dynamicShell.NameSpace(CSIDL_BITBUCKET);
                }
                catch
                {
                    return false;
                }

                if (recycleBin == null)
                    return false;

                var dynamicRecycleBin = recycleBin;

                items = TryInvokeMember(dynamicRecycleBin, "Items", BindingFlags.InvokeMethod, null);
                if (items == null)
                    return false;

                if (items == null)
                    return false;

                var itemsCollection = items;
                int count = TryGetPropertyInt(itemsCollection, "Count");
                if (count <= 0)
                    return false;

                string fileName = Path.GetFileName(originalPath);
                string? originalDirectory = Path.GetDirectoryName(originalPath);

                bool TryDeleteItem(object dynamicItem)
                {
                    try
                    {
                        object? verbsObj = TryInvokeMember(dynamicItem, "Verbs", BindingFlags.InvokeMethod, null);

                        if (verbsObj != null)
                        {
                            int verbCount = TryGetPropertyInt(verbsObj, "Count");

                            for (int j = 0; j < verbCount; j++)
                            {
                                object? verbObj = TryInvokeMember(verbsObj, "Item", BindingFlags.InvokeMethod, new object[] { j });
                                if (verbObj == null) continue;

                                var verbName = SafeToString(TryGetProperty(verbObj, "Name"));
                                if (string.IsNullOrWhiteSpace(verbName)) continue;

                                var normalized = verbName.Replace("&", string.Empty, StringComparison.OrdinalIgnoreCase);

                                bool isDeleteVerb =
                                    normalized.Contains("削除", StringComparison.OrdinalIgnoreCase) ||
                                    normalized.Contains("Delete", StringComparison.OrdinalIgnoreCase) ||
                                    normalized.Contains("Permanently", StringComparison.OrdinalIgnoreCase) ||
                                    normalized.Contains("完全に削除", StringComparison.OrdinalIgnoreCase);

                                if (!isDeleteVerb) continue;

                                try
                                {
                                    TryInvokeMember(verbObj, "DoIt", BindingFlags.InvokeMethod, null);
                                    Thread.Sleep(100);
                                    return true;
                                }
                                catch
                                {
                                    // 次の verb を試す
                                }
                            }
                        }
                    }
                    catch
                    {
                        // Verbs 探索自体が失敗する環境もあるため、フォールバックへ
                    }

                    string[] fallbackVerbs = new[] { "Delete", "DELETE", "削除", "完全に削除" };
                    foreach (var v in fallbackVerbs)
                    {
                        try
                        {
                            TryInvokeMember(dynamicItem, "InvokeVerb", BindingFlags.InvokeMethod, new object[] { v });
                            Thread.Sleep(100);
                            return true;
                        }
                        catch
                        {
                            // 次を試す
                        }
                    }

                    return false;
                }

                bool zeroBased = TryInvokeMember(itemsCollection, "Item", BindingFlags.InvokeMethod, new object[] { 0 }) != null;

                int firstIndex = zeroBased ? 0 : 1;
                int lastExclusive = zeroBased ? count : count + 1;

                var candidates = new List<(int Score, DateTime? DateDeleted, dynamic Item)>();

                for (int i = firstIndex; i < lastExclusive; i++)
                {
                    object? itemObj = TryInvokeMember(itemsCollection, "Item", BindingFlags.InvokeMethod, new object[] { i });
                    if (itemObj == null) continue;

                    object dynamicItem = itemObj;

                    var originalLocation = SafeToString(TryGetExtendedProperty(dynamicItem, "System.Recycle.OriginalLocation"));
                    var dateDeleted = TryToDateTime(TryGetExtendedProperty(dynamicItem, "System.Recycle.DateDeleted"));

                    var itemName =
                        SafeToString(TryGetProperty(dynamicItem, "Name")) ??
                        SafeToString(TryGetExtendedProperty(dynamicItem, "System.ItemNameDisplay")) ??
                        SafeToString(TryGetExtendedProperty(dynamicItem, "System.ItemNameDisplayWithoutExtension"));

                    string? derivedFullPath = null;
                    if (!string.IsNullOrWhiteSpace(originalLocation))
                    {
                        if (LooksLikeFullPath(originalLocation) &&
                            string.Equals(originalLocation, originalPath, StringComparison.OrdinalIgnoreCase))
                        {
                            derivedFullPath = originalLocation;
                        }
                        else if (!string.IsNullOrEmpty(originalDirectory) &&
                                 string.Equals(originalLocation, originalDirectory, StringComparison.OrdinalIgnoreCase))
                        {
                            derivedFullPath = Path.Combine(originalLocation, fileName);
                        }
                        else if (LooksLikeFullPath(originalLocation) &&
                                 string.Equals(Path.GetFileName(originalLocation), fileName, StringComparison.OrdinalIgnoreCase))
                        {
                            derivedFullPath = originalLocation;
                        }
                    }

                    int score = 0;

                    bool exactPathMatch =
                        (!string.IsNullOrEmpty(originalLocation) && string.Equals(originalLocation, originalPath, StringComparison.OrdinalIgnoreCase)) ||
                        (!string.IsNullOrEmpty(derivedFullPath) && string.Equals(derivedFullPath, originalPath, StringComparison.OrdinalIgnoreCase));

                    if (exactPathMatch) score += 1000;

                    if (!string.IsNullOrEmpty(itemName) &&
                        string.Equals(itemName, fileName, StringComparison.OrdinalIgnoreCase))
                    {
                        score += 120;
                    }

                    if (!string.IsNullOrEmpty(originalDirectory) &&
                        !string.IsNullOrEmpty(originalLocation) &&
                        string.Equals(originalLocation, originalDirectory, StringComparison.OrdinalIgnoreCase))
                    {
                        score += 60;
                    }

                    if (deletedAt.HasValue && dateDeleted.HasValue)
                    {
                        var minutes = Math.Abs((dateDeleted.Value - deletedAt.Value).TotalMinutes);
                        score += Math.Max(0, 80 - (int)(minutes * 8));
                    }
                    else if (deletedAt.HasValue && !dateDeleted.HasValue)
                    {
                        score += 10;
                    }

                    if (score > 0)
                        candidates.Add((score, dateDeleted, dynamicItem));
                }

                if (candidates.Count == 0)
                    return false;

                foreach (var c in candidates
                             .OrderByDescending(x => x.Score)
                             .ThenByDescending(x => x.DateDeleted ?? DateTime.MinValue)
                             .Take(25))
                {
                    if (TryDeleteItem(c.Item))
                        return true;
                }
            }
            catch
            {
                return false;
            }
            finally
            {
                try
                {
                    if (items != null && Marshal.IsComObject(items))
                    {
                        Marshal.ReleaseComObject(items);
                    }
                }
                catch { }

                try
                {
                    if (recycleBin != null && Marshal.IsComObject(recycleBin))
                    {
                        Marshal.ReleaseComObject(recycleBin);
                    }
                }
                catch { }

                try
                {
                    if (shell != null && Marshal.IsComObject(shell))
                    {
                        Marshal.ReleaseComObject(shell);
                    }
                }
                catch { }
            }

            return false;
        }

        public bool StartShellDragFromRecycleBin(IEnumerable<Models.FileSystemItem> items, IntPtr ownerHwnd)
        {
            var itemList = items?.Where(i => i != null).ToList();
            if (itemList == null || itemList.Count == 0)
                return false;

            object? shell = null;
            object? recycleBin = null;
            object? itemsObj = null;
            IntPtr desktopFolderPtr = IntPtr.Zero;
            IntPtr pidlRecycleBin = IntPtr.Zero;
            IShellFolder? recycleBinFolder = null;
            ComIDataObject? dataObject = null;
            var childPidls = new List<IntPtr>();
            var absPidls = new List<IntPtr>();
            int hr = 0;

            try
            {
                Type? shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null)
                    return false;

                shell = Activator.CreateInstance(shellType);
                if (shell == null)
                    return false;

                dynamic dynamicShell = shell;
                try
                {
                    recycleBin = dynamicShell.NameSpace(CSIDL_BITBUCKET);
                }
                catch
                {
                    return false;
                }

                if (recycleBin == null)
                    return false;

                itemsObj = TryInvokeMember(recycleBin, "Items", BindingFlags.InvokeMethod, null);
                if (itemsObj == null)
                    return false;

                int count = TryGetPropertyInt(itemsObj, "Count");
                if (count <= 0)
                    return false;

                var entries = new List<RecycleBinEntry>(count);
                for (int i = 0; i < count; i++)
                {
                    var itemObj = TryInvokeMember(itemsObj, "Item", BindingFlags.InvokeMethod, new object[] { i });
                    if (itemObj == null)
                        continue;

                    var originalLocation = SafeToString(TryGetExtendedProperty(itemObj, "System.Recycle.OriginalLocation"));
                    var dateDeleted = TryToDateTime(TryGetExtendedProperty(itemObj, "System.Recycle.DateDeleted"));
                    var itemName =
                        SafeToString(TryGetProperty(itemObj, "Name")) ??
                        SafeToString(TryGetExtendedProperty(itemObj, "System.ItemNameDisplay")) ??
                        SafeToString(TryGetExtendedProperty(itemObj, "System.ItemNameDisplayWithoutExtension"));

                    entries.Add(new RecycleBinEntry(itemObj, originalLocation, itemName, dateDeleted));
                }

                var selectedEntries = new List<RecycleBinEntry>(itemList.Count);
                var remaining = new List<RecycleBinEntry>(entries);

                foreach (var target in itemList)
                {
                    var targetPath = string.IsNullOrWhiteSpace(target.FullPath) ? target.OriginalPath : target.FullPath;
                    var targetDirectory = string.IsNullOrWhiteSpace(targetPath) ? null : Path.GetDirectoryName(targetPath);
                    var targetName = !string.IsNullOrWhiteSpace(targetPath) ? Path.GetFileName(targetPath) : target.Name;
                    var targetDeletedAt = target.DeletedDate == DateTime.MinValue ? (DateTime?)null : target.DeletedDate;

                    int bestScore = int.MinValue;
                    int bestIndex = -1;
                    for (int i = 0; i < remaining.Count; i++)
                    {
                        var entry = remaining[i];
                        int score = 0;

                        if (!string.IsNullOrEmpty(entry.ItemName) &&
                            string.Equals(entry.ItemName, targetName, StringComparison.OrdinalIgnoreCase))
                        {
                            score += 120;
                        }

                        if (!string.IsNullOrEmpty(entry.OriginalLocation) &&
                            !string.IsNullOrEmpty(targetDirectory) &&
                            string.Equals(entry.OriginalLocation, targetDirectory, StringComparison.OrdinalIgnoreCase))
                        {
                            score += 80;
                        }

                        if (targetDeletedAt.HasValue && entry.DateDeleted.HasValue)
                        {
                            var minutes = Math.Abs((entry.DateDeleted.Value - targetDeletedAt.Value).TotalMinutes);
                            score += Math.Max(0, 60 - (int)(minutes * 6));
                        }

                        if (score > bestScore)
                        {
                            bestScore = score;
                            bestIndex = i;
                        }
                    }

                    if (bestIndex >= 0)
                    {
                        selectedEntries.Add(remaining[bestIndex]);
                        remaining.RemoveAt(bestIndex);
                    }
                }

                if (selectedEntries.Count == 0)
                    return false;

                hr = Win32.SHGetDesktopFolder(out desktopFolderPtr);
                if (hr != 0 || desktopFolderPtr == IntPtr.Zero)
                    return false;

                var desktopFolder = (IShellFolder)Marshal.GetObjectForIUnknown(desktopFolderPtr);
                try
                {
                    uint attrs = 0;
                    hr = Win32.SHParseDisplayName("shell:RecycleBinFolder", IntPtr.Zero, out pidlRecycleBin, 0, out attrs);
                    if (hr != 0 || pidlRecycleBin == IntPtr.Zero)
                        return false;

                    var iidShellFolder = IID_IShellFolder;
                    desktopFolder.BindToObject(pidlRecycleBin, IntPtr.Zero, ref iidShellFolder, out object folderObj);
                    recycleBinFolder = (IShellFolder)folderObj;
                }
                finally
                {
                    Marshal.ReleaseComObject(desktopFolder);
                }

                foreach (var entry in selectedEntries)
                {
                    hr = Win32.SHGetIDListFromObject(entry.Item, out var pidlItem);
                    if (hr != 0 || pidlItem == IntPtr.Zero)
                        continue;

                    absPidls.Add(pidlItem);

                    var relative = Win32.ILFindLastID(pidlItem);
                    if (relative != IntPtr.Zero)
                    {
                        childPidls.Add(relative);
                    }
                }

                if (childPidls.Count == 0 || recycleBinFolder == null)
                    return false;

                var iidDataObject = IID_IDataObject;
                hr = Win32.SHCreateDataObject(pidlRecycleBin, (uint)childPidls.Count, childPidls.ToArray(), IntPtr.Zero, ref iidDataObject, out dataObject);
                if (hr != 0 || dataObject == null)
                    return false;

                if (pidlRecycleBin != IntPtr.Zero)
                {
                    var dragSourceHelper = (IDragSourceHelper)new DragSourceHelper();
                    dragSourceHelper.InitializeFromIDList(pidlRecycleBin, dataObject);
                }

                int oleHr = Win32.OleInitialize(IntPtr.Zero);
                bool oleInitialized = oleHr >= 0;

                var dropSource = new ShellDropSource();
                int effect;
                hr = Win32.SHDoDragDrop(ownerHwnd, dataObject, dropSource, (int)(DropEffect.Move | DropEffect.Copy | DropEffect.Link), out effect);

                if (oleInitialized)
                {
                    Win32.OleUninitialize();
                }

                return hr == 0;
            }
            catch
            {
                return false;
            }
            finally
            {
                foreach (var pidl in absPidls)
                {
                    if (pidl != IntPtr.Zero)
                        Win32.CoTaskMemFree(pidl);
                }

                if (dataObject != null && Marshal.IsComObject(dataObject))
                {
                    Marshal.ReleaseComObject(dataObject);
                }

                if (recycleBinFolder != null && Marshal.IsComObject(recycleBinFolder))
                {
                    Marshal.ReleaseComObject(recycleBinFolder);
                }

                if (itemsObj != null && Marshal.IsComObject(itemsObj))
                {
                    Marshal.ReleaseComObject(itemsObj);
                }

                if (recycleBin != null && Marshal.IsComObject(recycleBin))
                {
                    Marshal.ReleaseComObject(recycleBin);
                }

                if (shell != null && Marshal.IsComObject(shell))
                {
                    Marshal.ReleaseComObject(shell);
                }

                if (desktopFolderPtr != IntPtr.Zero)
                {
                    Marshal.Release(desktopFolderPtr);
                }

                if (pidlRecycleBin != IntPtr.Zero)
                {
                    Win32.CoTaskMemFree(pidlRecycleBin);
                }
            }
        }

        public System.Windows.IDataObject? CreateShellDataObjectForRecycleBinItems(IEnumerable<Models.FileSystemItem> items)
        {
            var itemList = items?.Where(i => i != null).ToList();
            if (itemList == null || itemList.Count == 0)
                return null;

            object? shell = null;
            object? recycleBin = null;
            object? itemsObj = null;
            IntPtr pidlRecycleBin = IntPtr.Zero;
            var absPidls = new List<IntPtr>();
            var childPidls = new List<IntPtr>();
            bool keepResources = false;
            try
            {
                Type? shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null)
                    return null;

                shell = Activator.CreateInstance(shellType);
                if (shell == null)
                    return null;

                dynamic dynamicShell = shell;
                recycleBin = dynamicShell.NameSpace(CSIDL_BITBUCKET);
                if (recycleBin == null)
                    return null;

                itemsObj = TryInvokeMember(recycleBin, "Items", BindingFlags.InvokeMethod, null);
                if (itemsObj == null)
                    return null;

                int count = TryGetPropertyInt(itemsObj, "Count");
                if (count <= 0)
                    return null;

                var entries = new List<RecycleBinEntry>(count);
                for (int i = 0; i < count; i++)
                {
                    var itemObj = TryInvokeMember(itemsObj, "Item", BindingFlags.InvokeMethod, new object[] { i });
                    if (itemObj == null)
                        continue;

                    string originalLocation = string.Empty;
                    string deletedDateText = string.Empty;
                    try
                    {
                        var details1 = TryInvokeMember(recycleBin, "GetDetailsOf", BindingFlags.InvokeMethod, new object[] { itemObj, 1 });
                        var details2 = TryInvokeMember(recycleBin, "GetDetailsOf", BindingFlags.InvokeMethod, new object[] { itemObj, 2 });
                        originalLocation = SafeToString(details1) ?? string.Empty;
                        deletedDateText = SafeToString(details2) ?? string.Empty;
                    }
                    catch
                    {
                        // 取得失敗時は空のまま
                    }

                    var originalLocationFallback = SafeToString(TryGetExtendedProperty(itemObj, "System.Recycle.OriginalLocation"));
                    if (!string.IsNullOrWhiteSpace(originalLocationFallback))
                    {
                        originalLocation = originalLocationFallback;
                    }

                    var dateDeleted = TryToDateTime(TryGetExtendedProperty(itemObj, "System.Recycle.DateDeleted"));
                    var itemName =
                        SafeToString(TryGetProperty(itemObj, "Name")) ??
                        SafeToString(TryGetExtendedProperty(itemObj, "System.ItemNameDisplay")) ??
                        SafeToString(TryGetExtendedProperty(itemObj, "System.ItemNameDisplayWithoutExtension"));

                    entries.Add(new RecycleBinEntry(itemObj, originalLocation, itemName, dateDeleted)
                    {
                        DeletedDateText = deletedDateText
                    });
                }

                var selectedEntries = MatchRecycleBinEntries(itemList, entries, out _);

                if (selectedEntries.Count == 0)
                    return null;

                uint attrs = 0;
                int hr = Win32.SHParseDisplayName("shell:RecycleBinFolder", IntPtr.Zero, out pidlRecycleBin, 0, out attrs);
                if (hr != 0 || pidlRecycleBin == IntPtr.Zero)
                    return null;

                foreach (var entry in selectedEntries)
                {
                    int hr2 = Win32.SHGetIDListFromObject(entry.Item, out var pidlItem);
                    try
                    {
                        if (hr2 != 0 || pidlItem == IntPtr.Zero)
                            continue;

                        absPidls.Add(pidlItem);

                        var relative = Win32.ILFindLastID(pidlItem);
                        if (relative != IntPtr.Zero)
                        {
                            var cloned = Win32.ILClone(relative);
                            if (cloned != IntPtr.Zero)
                                childPidls.Add(cloned);
                        }
                    }
                    finally
                    {
                        // ★ここが重要：FolderItem を解放
                        if (entry.Item != null && Marshal.IsComObject(entry.Item))
                            Marshal.ReleaseComObject(entry.Item);
                    }
                }

                if (childPidls.Count == 0)
                    return null;

                var iidDataObject = IID_IDataObject;
                hr = Win32.SHCreateDataObject(pidlRecycleBin, (uint)childPidls.Count, childPidls.ToArray(), IntPtr.Zero, ref iidDataObject, out var dataObject);
                if (hr != 0 || dataObject == null)
                    return null;

                keepResources = true;
                return new ShellDragDataObject(dataObject, childPidls, pidlRecycleBin);
            }
            catch
            {
                return null;
            }
            finally
            {
                if (itemsObj != null && Marshal.IsComObject(itemsObj))
                {
                    Marshal.ReleaseComObject(itemsObj);
                }

                if (recycleBin != null && Marshal.IsComObject(recycleBin))
                {
                    Marshal.ReleaseComObject(recycleBin);
                }

                if (shell != null && Marshal.IsComObject(shell))
                {
                    Marshal.ReleaseComObject(shell);
                }

                if (!keepResources)
                {
                    foreach (var pidl in absPidls)
                    {
                        if (pidl != IntPtr.Zero)
                            Win32.CoTaskMemFree(pidl);
                    }

                    foreach (var pidl in childPidls)
                    {
                        if (pidl != IntPtr.Zero)
                            Win32.CoTaskMemFree(pidl);
                    }

                    if (pidlRecycleBin != IntPtr.Zero)
                    {
                        Win32.CoTaskMemFree(pidlRecycleBin);
                    }
                }
            }
        }

        /// <summary>
        /// ごみ箱の現在一覧と照合し、既に存在しないアイテムを返します。
        /// </summary>
        public IReadOnlyList<Models.FileSystemItem> GetMissingRecycleBinItems(IEnumerable<Models.FileSystemItem> items)
        {
            var itemList = items?.Where(i => i != null).ToList();
            if (itemList == null || itemList.Count == 0)
                return Array.Empty<Models.FileSystemItem>();

            object? shell = null;
            object? recycleBin = null;
            object? itemsObj = null;
            try
            {
                Type? shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null)
                    return Array.Empty<Models.FileSystemItem>();

                shell = Activator.CreateInstance(shellType);
                if (shell == null)
                    return Array.Empty<Models.FileSystemItem>();

                dynamic dynamicShell = shell;
                recycleBin = dynamicShell.NameSpace(CSIDL_BITBUCKET);
                if (recycleBin == null)
                    return Array.Empty<Models.FileSystemItem>();

                itemsObj = TryInvokeMember(recycleBin, "Items", BindingFlags.InvokeMethod, null);
                if (itemsObj == null)
                    return Array.Empty<Models.FileSystemItem>();

                int count = TryGetPropertyInt(itemsObj, "Count");
                if (count <= 0)
                    return Array.Empty<Models.FileSystemItem>();

                var entries = new List<RecycleBinEntry>(count);
                for (int i = 0; i < count; i++)
                {
                    var itemObj = TryInvokeMember(itemsObj, "Item", BindingFlags.InvokeMethod, new object[] { i });
                    if (itemObj == null)
                        continue;

                    string originalLocation = string.Empty;
                    string deletedDateText = string.Empty;
                    try
                    {
                        var details1 = TryInvokeMember(recycleBin, "GetDetailsOf", BindingFlags.InvokeMethod, new object[] { itemObj, 1 });
                        var details2 = TryInvokeMember(recycleBin, "GetDetailsOf", BindingFlags.InvokeMethod, new object[] { itemObj, 2 });
                        originalLocation = SafeToString(details1) ?? string.Empty;
                        deletedDateText = SafeToString(details2) ?? string.Empty;
                    }
                    catch
                    {
                        // ignore
                    }

                    var originalLocationFallback = SafeToString(TryGetExtendedProperty(itemObj, "System.Recycle.OriginalLocation"));
                    if (!string.IsNullOrWhiteSpace(originalLocationFallback))
                    {
                        originalLocation = originalLocationFallback;
                    }

                    var dateDeleted = TryToDateTime(TryGetExtendedProperty(itemObj, "System.Recycle.DateDeleted"));
                    var itemName =
                        SafeToString(TryGetProperty(itemObj, "Name")) ??
                        SafeToString(TryGetExtendedProperty(itemObj, "System.ItemNameDisplay")) ??
                        SafeToString(TryGetExtendedProperty(itemObj, "System.ItemNameDisplayWithoutExtension"));

                    entries.Add(new RecycleBinEntry(itemObj, originalLocation, itemName, dateDeleted)
                    {
                        DeletedDateText = deletedDateText
                    });
                }

                _ = MatchRecycleBinEntries(itemList, entries, out var missing);
                return missing;
            }
            catch
            {
                return Array.Empty<Models.FileSystemItem>();
            }
            finally
            {
                if (itemsObj != null && Marshal.IsComObject(itemsObj))
                {
                    Marshal.ReleaseComObject(itemsObj);
                }

                if (recycleBin != null && Marshal.IsComObject(recycleBin))
                {
                    Marshal.ReleaseComObject(recycleBin);
                }

                if (shell != null && Marshal.IsComObject(shell))
                {
                    Marshal.ReleaseComObject(shell);
                }
            }
        }

        /// <summary>
        /// 一覧の項目とごみ箱エントリをスコアで照合し、見つからない項目も返します。
        /// </summary>
        private static List<RecycleBinEntry> MatchRecycleBinEntries(
            List<Models.FileSystemItem> itemList,
            List<RecycleBinEntry> entries,
            out List<Models.FileSystemItem> missingItems)
        {
            var selectedEntries = new List<RecycleBinEntry>(itemList.Count);
            var remaining = new List<RecycleBinEntry>(entries);
            missingItems = new List<Models.FileSystemItem>();

            foreach (var target in itemList)
            {
                var targetDirectory = string.IsNullOrWhiteSpace(target.OriginalPath)
                    ? Path.GetDirectoryName(target.FullPath)
                    : target.OriginalPath;
                var targetName = !string.IsNullOrWhiteSpace(target.FullPath)
                    ? Path.GetFileName(target.FullPath)
                    : target.Name;
                var targetDeletedAt = target.DeletedDate == DateTime.MinValue ? (DateTime?)null : target.DeletedDate;
                var targetDeletedText = target.DeletedDateText ?? string.Empty;

                int bestScore = int.MinValue;
                int bestIndex = -1;
                for (int i = 0; i < remaining.Count; i++)
                {
                    var entry = remaining[i];
                    int score = 0;

                    if (!string.IsNullOrEmpty(entry.ItemName) &&
                        string.Equals(entry.ItemName, targetName, StringComparison.OrdinalIgnoreCase))
                    {
                        score += 120;
                    }

                    if (!string.IsNullOrEmpty(entry.OriginalLocation) &&
                        !string.IsNullOrEmpty(targetDirectory) &&
                        string.Equals(entry.OriginalLocation, targetDirectory, StringComparison.OrdinalIgnoreCase))
                    {
                        score += 80;
                    }

                    if (!string.IsNullOrEmpty(entry.DeletedDateText) &&
                        !string.IsNullOrEmpty(targetDeletedText) &&
                        string.Equals(entry.DeletedDateText, targetDeletedText, StringComparison.OrdinalIgnoreCase))
                    {
                        score += 60;
                    }

                    if (targetDeletedAt.HasValue && entry.DateDeleted.HasValue)
                    {
                        var minutes = Math.Abs((entry.DateDeleted.Value - targetDeletedAt.Value).TotalMinutes);
                        score += Math.Max(0, 60 - (int)(minutes * 6));
                    }

                    if (score > bestScore)
                    {
                        bestScore = score;
                        bestIndex = i;
                    }
                }

                if (bestIndex >= 0)
                {
                    selectedEntries.Add(remaining[bestIndex]);
                    remaining.RemoveAt(bestIndex);
                }
                else
                {
                    missingItems.Add(target);
                }
            }

            return selectedEntries;
        }

        private sealed class ShellDragDataObject : System.Windows.IDataObject
        {
            private readonly System.Windows.IDataObject _inner;
            private readonly List<IntPtr> _childPidls;
            private readonly IntPtr _pidlRecycleBin;

            public ShellDragDataObject(
                ComIDataObject dataObject,
                List<IntPtr> childPidls,
                IntPtr pidlRecycleBin)
            {
                _inner = new WpfDataObject(dataObject);
                _childPidls = childPidls;
                _pidlRecycleBin = pidlRecycleBin;
            }

            ~ShellDragDataObject()
            {
                try
                {
                    foreach (var pidl in _childPidls)
                    {
                        if (pidl != IntPtr.Zero)
                            Win32.CoTaskMemFree(pidl);
                    }

                    if (_pidlRecycleBin != IntPtr.Zero)
                    {
                        Win32.CoTaskMemFree(_pidlRecycleBin);
                    }
                }
                catch
                {
                    // ignore cleanup errors
                }
            }

            public object? GetData(string format, bool autoConvert)
                => _inner.GetData(format, autoConvert);

            public object? GetData(string format)
                => _inner.GetData(format);

            public object? GetData(Type format)
                => _inner.GetData(format);

            public bool GetDataPresent(string format, bool autoConvert)
                => _inner.GetDataPresent(format, autoConvert);

            public bool GetDataPresent(string format)
                => _inner.GetDataPresent(format);

            public bool GetDataPresent(Type format)
                => _inner.GetDataPresent(format);

            public string[] GetFormats(bool autoConvert)
                => _inner.GetFormats(autoConvert);

            public string[] GetFormats()
                => _inner.GetFormats();

            public void SetData(object data)
                => _inner.SetData(data);

            public void SetData(string format, object data)
                => _inner.SetData(format, data);

            public void SetData(string format, object data, bool autoConvert)
                => _inner.SetData(format, data, autoConvert);

            public void SetData(Type format, object data)
                => _inner.SetData(format, data);
        }

        private static string? SafeToString(object? value)
        {
            try { return value?.ToString(); } catch { return null; }
        }

        private static DateTime? TryToDateTime(object? value)
        {
            try
            {
                if (value == null) return null;
                return Convert.ToDateTime(value);
            }
            catch
            {
                return null;
            }
        }

        private static object? TryGetExtendedProperty(object dynamicItem, string propertyName)
        {
            return TryInvokeMember(dynamicItem, "ExtendedProperty", BindingFlags.InvokeMethod, new object[] { propertyName });
        }

        private static bool LooksLikeFullPath(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return false;
            // 例: C:\...
            return value.Length >= 3 && char.IsLetter(value[0]) && value[1] == ':' && (value[2] == '\\' || value[2] == '/');
        }

        private static object? TryInvokeMember(object target, string memberName, BindingFlags flags, object?[]? args)
        {
            try
            {
                return target.GetType().InvokeMember(memberName, flags, null, target, args);
            }
            catch
            {
                return null;
            }
        }

        private static object? TryGetProperty(object target, string propertyName)
        {
            return TryInvokeMember(target, propertyName, BindingFlags.GetProperty, null);
        }

        private static int TryGetPropertyInt(object target, string propertyName)
        {
            var value = TryGetProperty(target, propertyName);
            if (value == null)
                return 0;

            try
            {
                return Convert.ToInt32(value);
            }
            catch
            {
                return 0;
            }
        }

        private struct RecycleBinEntry
        {
            public RecycleBinEntry(object item, string? originalLocation, string? itemName, DateTime? dateDeleted)
            {
                Item = item;
                OriginalLocation = originalLocation;
                ItemName = itemName;
                DateDeleted = dateDeleted;
                DeletedDateText = string.Empty;
            }

            public object Item { get; }
            public string? OriginalLocation { get; }
            public string? ItemName { get; }
            public DateTime? DateDeleted { get; }
            public string DeletedDateText { get; set; }
        }

        [ComImport]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        [Guid("000214E6-0000-0000-C000-000000000046")]
        private interface IShellFolder
        {
            void ParseDisplayName(IntPtr hwnd, IntPtr pbc, [MarshalAs(UnmanagedType.LPWStr)] string pszDisplayName, ref uint pchEaten, out IntPtr ppidl, ref uint pdwAttributes);
            void EnumObjects(IntPtr hwnd, int grfFlags, out IntPtr ppenumIDList);
            void BindToObject(IntPtr pidl, IntPtr pbc, [In] ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out object ppv);
            void BindToStorage(IntPtr pidl, IntPtr pbc, [In] ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out object ppv);
            [PreserveSig] int CompareIDs(IntPtr lParam, IntPtr pidl1, IntPtr pidl2);
            void CreateViewObject(IntPtr hwndOwner, [In] ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out object ppv);
            void GetAttributesOf(uint cidl, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] IntPtr[] apidl, ref uint rgfInOut);
            void GetUIObjectOf(IntPtr hwndOwner, uint cidl, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] IntPtr[] apidl, [In] ref Guid riid, ref uint rgfReserved, [MarshalAs(UnmanagedType.Interface)] out object ppv);
            void GetDisplayNameOf(IntPtr pidl, uint uFlags, IntPtr pName);
            void SetNameOf(IntPtr hwnd, IntPtr pidl, [MarshalAs(UnmanagedType.LPWStr)] string pszName, uint uFlags, out IntPtr ppidlOut);
        }

        [ComImport]
        [Guid("4657278A-411B-11d2-839A-00C04FD918D0")]
        private class DragSourceHelper
        {
        }

        [ComImport]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        [Guid("DE5BF786-477A-11d2-839D-00C04FD918D0")]
        private interface IDragSourceHelper
        {
            void InitializeFromBitmap(ref SHDRAGIMAGE pshdi, [MarshalAs(UnmanagedType.Interface)] ComIDataObject dataObject);
            void InitializeFromIDList(IntPtr pidl, [MarshalAs(UnmanagedType.Interface)] ComIDataObject dataObject);
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct SHDRAGIMAGE
        {
            public SIZE sizeDragImage;
            public POINT ptOffset;
            public IntPtr hbmpDragImage;
            public int crColorKey;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct SIZE
        {
            public int cx;
            public int cy;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int x;
            public int y;
        }

        [ComImport]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        [Guid("00000121-0000-0000-C000-000000000046")]
        private interface IDropSource
        {
            int QueryContinueDrag([MarshalAs(UnmanagedType.Bool)] bool fEscapePressed, uint grfKeyState);
            int GiveFeedback(uint dwEffect);
        }

        private sealed class ShellDropSource : IDropSource
        {
            private const int DRAGDROP_S_DROP = 0x00040100;
            private const int DRAGDROP_S_CANCEL = 0x00040101;
            private const int DRAGDROP_S_USEDEFAULTCURSORS = 0x00040102;

            public int QueryContinueDrag(bool fEscapePressed, uint grfKeyState)
            {
                if (fEscapePressed)
                    return DRAGDROP_S_CANCEL;

                if ((grfKeyState & 1) == 0)
                    return DRAGDROP_S_DROP;

                return 0; // S_OK
            }

            public int GiveFeedback(uint dwEffect)
            {
                return DRAGDROP_S_USEDEFAULTCURSORS;
            }
        }

        [Flags]
        private enum DropEffect
        {
            None = 0,
            Copy = 1,
            Move = 2,
            Link = 4
        }

        private static class Win32
        {
            [DllImport("shell32.dll")]
            internal static extern int SHGetDesktopFolder(out IntPtr ppshf);

            [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
            internal static extern int SHParseDisplayName([MarshalAs(UnmanagedType.LPWStr)] string pszName, IntPtr pbc, out IntPtr ppidl, uint sfgaoIn, out uint psfgaoOut);

            [DllImport("shell32.dll")]
            internal static extern int SHGetIDListFromObject([MarshalAs(UnmanagedType.IUnknown)] object punk, out IntPtr ppidl);

            [DllImport("shell32.dll")]
            internal static extern IntPtr ILFindLastID(IntPtr pidl);

            [DllImport("shell32.dll")]
            internal static extern IntPtr ILClone(IntPtr pidl);

            [DllImport("shell32.dll")]
            internal static extern int SHCreateDataObject(IntPtr pidlFolder, uint cidl, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] IntPtr[] apidl, IntPtr pdtInner, ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out ComIDataObject dataObj);

            [DllImport("shell32.dll")]
            internal static extern int SHDoDragDrop(IntPtr hwnd, ComIDataObject dataObj, IDropSource dropSource, int okEffects, out int effect);

            [DllImport("ole32.dll")]
            internal static extern int OleInitialize(IntPtr pvReserved);

            [DllImport("ole32.dll")]
            internal static extern void OleUninitialize();

            [DllImport("ole32.dll")]
            internal static extern void CoTaskMemFree(IntPtr pv);
        }
    }
}

