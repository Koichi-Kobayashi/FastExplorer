using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace FastExplorer.Services
{
    /// <summary>
    /// ゴミ箱操作を提供するサービス
    /// </summary>
    public class RecycleBinService
    {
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

                dynamic dynamicRecycleBin = recycleBin;

                // ゴミ箱内のアイテムを取得
                try
                {
                    items = dynamicRecycleBin.Items();
                }
                catch
                {
                    return false;
                }

                if (items == null)
                    return false;

                dynamic dynamicItems = items;

                // アイテムのコレクションを反復処理
                int count;
                try
                {
                    count = dynamicItems.Count;
                }
                catch
                {
                    return false;
                }

                string fileName = Path.GetFileName(originalPath);
                string? originalDirectory = Path.GetDirectoryName(originalPath);

                static string? SafeToString(object? value)
                {
                    try { return value?.ToString(); } catch { return null; }
                }

                static DateTime? TryToDateTime(object? value)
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

                static object? TryGetExtendedProperty(dynamic dynamicItem, string propertyName)
                {
                    try { return dynamicItem.ExtendedProperty(propertyName); } catch { return null; }
                }

                static bool LooksLikeFullPath(string? value)
                {
                    if (string.IsNullOrWhiteSpace(value)) return false;
                    // 例: C:\...
                    return value.Length >= 3 && char.IsLetter(value[0]) && value[1] == ':' && (value[2] == '\\' || value[2] == '/');
                }

                bool IsRestored()
                {
                    return File.Exists(originalPath) || Directory.Exists(originalPath);
                }

                bool TryRestoreItem(dynamic dynamicItem)
                {
                    // まず Verbs() から復元コマンドを探して実行（ローカライズに強い）
                    try
                    {
                        object? verbsObj = null;
                        try { verbsObj = dynamicItem.Verbs(); } catch { verbsObj = null; }

                        if (verbsObj != null)
                        {
                            dynamic verbs = verbsObj;
                            int verbCount;
                            try { verbCount = verbs.Count; } catch { verbCount = 0; }

                            for (int j = 0; j < verbCount; j++)
                            {
                                object? verbObj = null;
                                try { verbObj = verbs.Item(j); } catch { continue; }
                                if (verbObj == null) continue;

                                dynamic verb = verbObj;
                                var verbName = SafeToString(verb.Name);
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
                                    verb.DoIt();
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
                            dynamicItem.InvokeVerb(v);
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
                bool zeroBased = true;
                try
                {
                    _ = dynamicItems.Item(0);
                }
                catch
                {
                    zeroBased = false;
                }

                int firstIndex = zeroBased ? 0 : 1;
                int lastExclusive = zeroBased ? count : count + 1;

                var candidates = new List<(int Score, DateTime? DateDeleted, dynamic Item)>();

                for (int i = firstIndex; i < lastExclusive; i++)
                {
                    object? itemObj = null;
                    try { itemObj = dynamicItems.Item(i); } catch { continue; }
                    if (itemObj == null) continue;

                    dynamic dynamicItem = itemObj;

                    // できるだけ多くの情報を取得してスコアリング
                    var originalLocation = SafeToString(TryGetExtendedProperty(dynamicItem, "System.Recycle.OriginalLocation"));
                    var dateDeleted = TryToDateTime(TryGetExtendedProperty(dynamicItem, "System.Recycle.DateDeleted"));

                    // ゴミ箱内の表示名（環境によっては $Rxxxx になり得るため、プロパティも試す）
                    var itemName =
                        SafeToString(dynamicItem.Name) ??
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
    }
}

