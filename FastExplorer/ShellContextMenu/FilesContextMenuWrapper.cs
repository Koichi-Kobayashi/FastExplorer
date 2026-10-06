// Copyright (c) Files Community
// Licensed under the MIT License.

using FastExplorer.Data;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FluentIcons.Common;
using Microsoft.Data.Sqlite;
using Microsoft.Win32;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Wpf.Ui.Controls;
using MenuItem = Wpf.Ui.Controls.MenuItem;
using TextBlock = System.Windows.Controls.TextBlock;
using WpfContextMenu = System.Windows.Controls.ContextMenu;

namespace FastExplorer.ShellContextMenu
{
    /// <summary>
    /// Wrapper for FilesContextMenu to display Windows shell context menu in WPF applications.
    /// Windowsのシェルコンテキストメニューをラップして表示します。
    /// ファイルとフォルダーで自動的に異なるメニューが表示されます。
    /// </summary>
    public class FilesContextMenuWrapper
    {
        private static readonly object _lockObject = new object();
        private static bool _isShowingMenu = false;
        private static WpfContextMenu? _currentContextMenu = null; // 現在表示中のメニューを保持
        private static FilesContextMenu? _currentBackgroundMenu = null; // 背景メニュー用の現在のメニュー
        private static ContextMenuLibrary.ContextMenu? _currentNativeContextMenu = null; // OS標準メニュー用の現在のメニュー（サブメニュー表示のため）

        // ContextMenuTypeのキャッシュ（パフォーマンス改善のため）
        private static ContextMenuType? _cachedContextMenuType = null;
        private static readonly object _cacheLock = new object();

        // メニュー項目実行中のタスクを追跡するためのクラス
        private class MenuInvocationTracker
        {
            private readonly List<Task> _pendingTasks = new List<Task>();
            private readonly object _lock = new object();
            private bool _isDisposed = false;

            public void AddTask(Task task)
            {
                if (task == null)
                    return;

                lock (_lock)
                {
                    if (_isDisposed)
                        return;
                    _pendingTasks.Add(task);

                    // タスクが完了したらリストから削除
                    task.ContinueWith(t =>
                    {
                        lock (_lock)
                        {
                            _pendingTasks.Remove(t);
                        }
                    }, TaskContinuationOptions.ExecuteSynchronously);
                }
            }

            public async Task WaitForCompletionAsync(TimeSpan timeout)
            {
                Task[] tasksToWait;
                lock (_lock)
                {
                    if (_pendingTasks.Count == 0)
                        return;
                    tasksToWait = _pendingTasks.ToArray();
                    _isDisposed = true;
                }

                try
                {
                    // すべてのタスクが完了するか、タイムアウトするまで待つ
                    // Task.WhenAllは、タスクがキャンセルされた場合にOperationCanceledExceptionをスローする可能性があるため、
                    // 個々のタスクを待機して、キャンセルや例外を適切に処理する
                    var delayTask = Task.Delay(timeout);

                    // すべてのタスクを待機（キャンセルされたタスクも含む）
                    foreach (var task in tasksToWait)
                    {
                        var completedTask = await Task.WhenAny(task, delayTask);
                        if (completedTask == delayTask)
                        {
                            // タイムアウト
                            break;
                        }

                        // タスクが完了した場合、例外やキャンセルを無視して継続
                        try
                        {
                            await task;
                        }
                        catch (OperationCanceledException)
                        {
                            // タスクがキャンセルされた場合は無視（メニューが閉じられたため）
                        }
                        catch (ObjectDisposedException)
                        {
                            // オブジェクトが破棄された場合は無視
                        }
                        catch (Exception)
                        {
                            throw;
                        }
                    }
                }
                catch (OperationCanceledException)
                {
                    // タイムアウトまたはキャンセルされた場合は無視
                }
                catch (ObjectDisposedException)
                {
                    // オブジェクトが破棄された場合は無視
                }
                catch (Exception)
                {
                throw;
                }
            }
        }

        /// <summary>
        /// Shows the Windows shell context menu for the specified file paths at the specified screen coordinates.
        /// Windowsのシェルコンテキストメニューを表示します。
        /// ファイルとフォルダーで自動的に異なるメニューが表示されます。
        /// </summary>
        /// <param name="filePaths">Array of file paths (ファイルパスの配列)</param>
        /// <param name="ownerWindow">Owner window (オーナーウィンドウ)</param>
        /// <param name="x">X coordinate in screen coordinates (スクリーン座標のX座標)</param>
        /// <param name="y">Y coordinate in screen coordinates (スクリーン座標のY座標)</param>
        /// <param name="onClosed">Optional callback when the menu is closed (メニューが閉じられたときのコールバック)</param>
        /// <param name="placementTarget">Optional placement target for the context menu (メニューの配置ターゲット)</param>
        /// <param name="onMenuItemClicked">Optional callback when a menu item is clicked (メニュー項目がクリックされたときのコールバック)</param>
        /// <param name="explorerViewModel">Optional ExplorerViewModel for creation workflow (作成処理用ViewModel)</param>
        public static void ShowContextMenu(string[] filePaths, Window ownerWindow, int x, int y, Action? onClosed = null, System.Windows.FrameworkElement? placementTarget = null, Action? onMenuItemClicked = null, ViewModels.Pages.ExplorerViewModel? explorerViewModel = null)
        {
            if (filePaths == null || filePaths.Length == 0)
                return;

            if (ownerWindow == null)
                return;

            // 設定を取得して、どちらのメニューを表示するか判定
            var contextMenuType = GetContextMenuType();

            if (contextMenuType == ContextMenuType.Custom)
            {
                // 独自右クリックメニューを表示（カスタムメニュー項目）
                ShowCustomContextMenu(filePaths, ownerWindow, x, y, onClosed, placementTarget, onMenuItemClicked, explorerViewModel);
                return;
            }

            // OS標準のメニューを表示（OSStandardまたはThemedShellのフォールバック）
            // ThemedShellは既にGetContextMenuTypeでOSStandardに変換されているため、ここではOSStandardとして処理される
            var hwnd = new WindowInteropHelper(ownerWindow).Handle;
            var shellContextMenuService = new ShellContextMenuService();

            // OS標準メニューもラッパー内で統一して処理
            // メニュー項目がクリックされたときにコールバックを呼び出す
            shellContextMenuService.ShowContextMenu(
                filePaths,
                hwnd,
                x,
                y,
                onMenuItemClicked);

            // OS標準メニューの場合は、TrackPopupMenuExが返った時点でメニューが閉じられているため、
            // コールバックは「メニューが閉じた」タイミングで即時呼ぶ（遅延させると体感が悪く、UIフラグの復帰も遅れる）
            onClosed?.Invoke();
        }

        /// <summary>
        /// フォルダーの空領域（背景）を右クリックしたときのコンテキストメニューを表示します。
        /// 新規作成などのメニュー項目が含まれます。
        /// </summary>
        /// <param name="folderPath">メニューを表示するフォルダーのパス。</param>
        /// <param name="ownerWindow">オーナーウィンドウ。</param>
        /// <param name="x">X座標（スクリーン座標）。</param>
        /// <param name="y">Y座標（スクリーン座標）。</param>
        /// <param name="onClosed">メニューが閉じられたときのコールバック。</param>
        /// <param name="placementTarget">メニューの配置ターゲット。</param>
        /// <param name="onMenuItemClicked">メニュー項目がクリックされたときのコールバック。</param>
        public static void ShowBackgroundContextMenu(string folderPath, Window ownerWindow, int x, int y, Action? onClosed = null, System.Windows.FrameworkElement? placementTarget = null, Action? onMenuItemClicked = null)
        {
            if (string.IsNullOrEmpty(folderPath))
                return;

            if (ownerWindow == null)
                return;

            // 設定を取得して、どちらのメニューを表示するか判定
            var contextMenuType = GetContextMenuType();

            if (contextMenuType == ContextMenuType.OSStandard)
            {
                // OS標準のメニューを表示（テーマカラーを適用しない）
                _ = ShowBackgroundContextMenuNativeAsync(folderPath, ownerWindow, x, y, onClosed, onMenuItemClicked);
                return;
            }
            else if (contextMenuType == ContextMenuType.Custom)
            {
                // 独自右クリックメニューはShowFolderContextMenuで処理されるため、ここでは処理しない
                return;
            }

            // ThemedShellが選択されていた場合はOSStandardにフォールバック（テーマカラー適用のメニューは削除されたため）
            // OS標準のメニューを表示
            _ = ShowBackgroundContextMenuNativeAsync(folderPath, ownerWindow, x, y, onClosed, onMenuItemClicked);
        }

        private static async Task ShowBackgroundContextMenuNativeAsync(string folderPath, Window ownerWindow, int x, int y, Action? onClosed = null, Action? onMenuItemClicked = null)
        {
            // UIスレッドで実行（Task.Runを削除）
            IntPtr pidl = IntPtr.Zero;
            IntPtr psfDesktop = IntPtr.Zero;
            IntPtr ppvFolder = IntPtr.Zero;
            ContextMenuLibrary.ContextMenu? contextMenu = null;
            IntPtr hMenu = IntPtr.Zero;

            try
            {
                var hwnd = new System.Windows.Interop.WindowInteropHelper(ownerWindow).Handle;

                    // PIDLを取得
                    uint attributes = 0;
                    var hr = ShellContextMenuService.Win32.SHParseDisplayName(folderPath, IntPtr.Zero, out pidl, 0, out attributes);
                    if (hr != 0 || pidl == IntPtr.Zero)
                    {
                        lock (_lockObject)
                        {
                            _isShowingMenu = false;
                        }
                        onClosed?.Invoke();
                        return;
                    }

                    // IShellFolderを取得
                    hr = ShellContextMenuService.Win32.SHGetDesktopFolder(out psfDesktop);
                    if (hr != 0 || psfDesktop == IntPtr.Zero)
                    {
                        lock (_lockObject)
                        {
                            _isShowingMenu = false;
                        }
                        onClosed?.Invoke();
                        return;
                    }

                    var desktopFolder = (ContextMenuLibrary.IShellFolder)System.Runtime.InteropServices.Marshal.GetObjectForIUnknown(psfDesktop);
                    if (desktopFolder == null)
                    {
                        lock (_lockObject)
                        {
                            _isShowingMenu = false;
                        }
                        onClosed?.Invoke();
                        return;
                    }

                    // フォルダーオブジェクトを取得
                    var guidIShellFolder = new Guid("000214e6-0000-0000-c000-000000000046");
                    desktopFolder.BindToObject(pidl, IntPtr.Zero, guidIShellFolder, out ppvFolder);
                    if (ppvFolder == IntPtr.Zero)
                    {
                        lock (_lockObject)
                        {
                            _isShowingMenu = false;
                        }
                        onClosed?.Invoke();
                        return;
                    }

                    try
                    {
                        var folder = (ContextMenuLibrary.IShellFolder)System.Runtime.InteropServices.Marshal.GetObjectForIUnknown(ppvFolder);
                        if (folder == null)
                        {
                            lock (_lockObject)
                            {
                                _isShowingMenu = false;
                            }
                            onClosed?.Invoke();
                            return;
                        }

                        // フォルダー背景のコンテキストメニューを作成（選択なし）
                        contextMenu = ContextMenuLibrary.ContextMenu.CreateFromFolderBackground(
                            hwnd,
                            folder);

                        if (contextMenu == null)
                        {
                            lock (_lockObject)
                            {
                                _isShowingMenu = false;
                            }
                            onClosed?.Invoke();
                            return;
                        }

                        // メニューを作成
                        hMenu = ShellContextMenuService.Win32.CreatePopupMenu();
                        if (hMenu == IntPtr.Zero)
                        {
                            lock (_lockObject)
                            {
                                _isShowingMenu = false;
                            }
                            onClosed?.Invoke();
                            return;
                        }

                        // メニューアイテムを追加
                        var idCmdFirst = 1u;
                        var idCmdLast = 0x7fffu;
                        var menuItemCount = contextMenu.QueryContextMenu(hMenu, 0u, idCmdFirst, idCmdLast, ContextMenuLibrary.CMF.CMF_NORMAL | ContextMenuLibrary.CMF.CMF_EXPLORE);

                        if (menuItemCount < 0)
                        {
                            lock (_lockObject)
                            {
                                _isShowingMenu = false;
                            }
                            onClosed?.Invoke();
                            return;
                        }

                        // メニューメッセージハンドラを設定（サブメニュー表示のため）
                        var source = System.Windows.Interop.HwndSource.FromHwnd(hwnd);
                        if (source != null)
                        {
                            // メニュー表示中は_currentNativeContextMenuを保持（サブメニュー表示のため）
                            lock (_lockObject)
                            {
                                _currentNativeContextMenu = contextMenu;
                            }

                            System.Windows.Interop.HwndSourceHook hook = (IntPtr hwndHook, int msg, IntPtr wParam, IntPtr lParam, ref bool handled) =>
                            {
                                ContextMenuLibrary.ContextMenu? currentMenu;
                                lock (_lockObject)
                                {
                                    currentMenu = _currentNativeContextMenu;
                                }

                                if (currentMenu != null && (msg == 0x0117 || msg == 0x002B || msg == 0x002C || msg == 0x0120)) // WM_INITMENUPOPUP, WM_DRAWITEM, WM_MEASUREITEM, WM_MENUCHAR
                                {
                                    var result = currentMenu.HandleMenuMsg((uint)msg, wParam, lParam);
                                    if (result != IntPtr.Zero)
                                    {
                                        handled = true;
                                        return result;
                                    }
                                }
                                return IntPtr.Zero;
                            };
                            source.AddHook(hook);

                            try
                            {
                                // TrackPopupMenuExを使用してメニューを表示
                                var cmd = (uint)ShellContextMenuService.Win32.TrackPopupMenuEx(
                                    hMenu,
                                    ShellContextMenuService.TPM.RETURNCMD | ShellContextMenuService.TPM.LEFTBUTTON,
                                    x,
                                    y,
                                    hwnd,
                                    IntPtr.Zero);

                                if (cmd != 0)
                                {
                                    // コマンドを実行
                                    onMenuItemClicked?.Invoke();

                                    var verbId = (cmd - idCmdFirst).ToString();
                                    contextMenu.InvokeCommand(
                                        hwnd,
                                        verbId,
                                        null,
                                        null,
                                        ContextMenuLibrary.CMIC.CMIC_MASK_UNICODE | ContextMenuLibrary.CMIC.CMIC_MASK_PTINVOKE);
                                }
                            }
                            finally
                            {
                                source.RemoveHook(hook);
                                lock (_lockObject)
                                {
                                    _currentNativeContextMenu = null;
                                }
                            }
                        }
                    }
                    finally
                    {
                        Marshal.Release(ppvFolder);
                    }

                    // OS標準メニューの場合は、TrackPopupMenuExが返った時点でメニューが閉じられているため、
                    // メニューが閉じた時点でフラグを戻し、コールバックは即時呼ぶ
                    lock (_lockObject)
                    {
                        _isShowingMenu = false;
                    }
                    onClosed?.Invoke();
                }
                catch (Exception)
                {
                    lock (_lockObject)
                    {
                        _isShowingMenu = false;
                    }
                    onClosed?.Invoke();
                    throw;
                }
                finally
                {
                    if (hMenu != IntPtr.Zero)
                    {
                        ShellContextMenuService.Win32.DestroyMenu(hMenu);
                    }

                    contextMenu?.Dispose();

                    if (psfDesktop != IntPtr.Zero)
                    {
                        Marshal.Release(psfDesktop);
                    }

                    if (pidl != IntPtr.Zero)
                    {
                        ShellContextMenuService.Win32.CoTaskMemFree(pidl);
                    }
                }
        }

        /// <summary>
        /// テーマカラー適用の背景メニューを表示します（廃止済み：ThemedShellは削除されました）
        /// </summary>
        [Obsolete("ThemedShell機能は削除されました。このメソッドは使用されていません。", true)]
        private static async Task ShowBackgroundContextMenuAsync(string folderPath, Window ownerWindow, int x, int y, Action? onClosed = null, System.Windows.FrameworkElement? placementTarget = null, Action? onMenuItemClicked = null)
        {
            FilesContextMenu? contextMenu = null;
            try
            {
                // Get background context menu from Files implementation
                var hwnd = new System.Windows.Interop.WindowInteropHelper(ownerWindow).Handle;
                contextMenu = await FilesContextMenu.GetContextMenuForFolderBackground(
                    folderPath,
                    hwnd,
                    flags: (uint)(Vanara.PInvoke.Shell32.CMF.CMF_NORMAL | Vanara.PInvoke.Shell32.CMF.CMF_EXPLORE));

                if (contextMenu == null)
                {
                    lock (_lockObject)
                    {
                        _isShowingMenu = false;
                    }
                    onClosed?.Invoke();
                    return;
                }

                // UIスレッドでメニューを構築（ShowContextMenuAsyncと同じ処理）
                WpfContextMenu? wpfContextMenu = null;
                Application.Current!.Dispatcher.Invoke(() =>
                {
                    // テーマカラーを取得
                    var backgroundBrush = ownerWindow.TryFindResource("ApplicationBackgroundBrush") as System.Windows.Media.Brush
                        ?? ownerWindow.TryFindResource("ControlFillColorDefaultBrush") as System.Windows.Media.Brush
                        ?? System.Windows.Media.Brushes.White;
                    var borderBrush = ownerWindow.TryFindResource("ControlStrokeColorDefaultBrush") as System.Windows.Media.Brush
                        ?? System.Windows.Media.Brushes.LightGray;
                    var foregroundBrush = ownerWindow.TryFindResource("TextFillColorPrimaryBrush") as System.Windows.Media.Brush
                        ?? System.Windows.Media.Brushes.Black;

                    // Build WPF ContextMenu from Win32 context menu items
                    wpfContextMenu = new WpfContextMenu
                    {
                        Background = backgroundBrush,
                        BorderBrush = borderBrush,
                        BorderThickness = new Thickness(1),
                        Padding = new Thickness(4),
                        MinWidth = 200,
                        MaxHeight = System.Windows.SystemParameters.PrimaryScreenHeight * 0.8,
                        PlacementTarget = placementTarget ?? (ownerWindow.Content as System.Windows.FrameworkElement) ?? ownerWindow,
                        StaysOpen = true,
                        Focusable = true,
                        IsOpen = false
                    };

                    // 現在表示中のメニューとして保存
                    lock (_lockObject)
                    {
                        _currentContextMenu = wpfContextMenu;
                    }

                    wpfContextMenu.PreviewMouseRightButtonUp += (s, e) =>
                    {
                        if (wpfContextMenu.IsOpen)
                        {
                            e.Handled = true;
                        }
                    };

                    // メニュー項目実行の追跡用オブジェクトを作成
                    var invocationTracker = new MenuInvocationTracker();

                    // contextMenuとinvocationTrackerをTagに保存
                    wpfContextMenu.Tag = new Tuple<FilesContextMenu, MenuInvocationTracker>(contextMenu, invocationTracker);
                    var filesContextMenuLocal = contextMenu;

                    var filesContextMenu = filesContextMenuLocal;
                    if (filesContextMenu.Items is not null)
                    {
                        BuildMenuItems(wpfContextMenu.Items, filesContextMenu, filesContextMenu.Items, foregroundBrush, invocationTracker, onMenuItemClicked);
                    }

                    // メニューが閉じられたときにcontextMenuを破棄し、フラグをリセット
                    var menuOpenTime = DateTime.Now;
                    wpfContextMenu.Closed += async (s, e) =>
                    {
                        try
                        {
                            var timeSinceOpen = DateTime.Now - menuOpenTime;

                            if (timeSinceOpen.TotalMilliseconds < 300 && wpfContextMenu.StaysOpen)
                            {
                                try
                                {
                                    var dispatcher = Application.Current?.Dispatcher;
                                    if (dispatcher != null && !dispatcher.HasShutdownStarted)
                                    {
                                        _ = dispatcher.BeginInvoke(new Action(() =>
                                        {
                                            if (!wpfContextMenu.IsOpen)
                                            {
                                                wpfContextMenu.IsOpen = true;
                                            }
                                        }), System.Windows.Threading.DispatcherPriority.Normal);
                                    }
                                }
                                catch
                                {
                                }
                                return;
                            }

                            lock (_lockObject)
                            {
                                _isShowingMenu = false;
                                if (_currentContextMenu == s as WpfContextMenu)
                                {
                                    _currentContextMenu = null;
                                }
                            }

                            if (s is WpfContextMenu menu && menu.Tag is Tuple<FilesContextMenu, MenuInvocationTracker> tag)
                            {
                                var cm = tag.Item1;
                                var tracker = tag.Item2;

                                try
                                {
                                    await tracker.WaitForCompletionAsync(TimeSpan.FromSeconds(2)).ConfigureAwait(false);
                                }
                                catch
                                {
                                }

                                try
                                {
                                    cm.Dispose();
                                }
                                catch
                                {
                                }
                                finally
                                {
                                    try
                                    {
                                        var dispatcher = Application.Current?.Dispatcher;
                                        if (dispatcher != null && !dispatcher.HasShutdownStarted)
                                        {
                                            dispatcher.Invoke(() =>
                                            {
                                                menu.Tag = null;
                                            }, System.Windows.Threading.DispatcherPriority.Background);
                                        }
                                        else
                                        {
                                            menu.Tag = null;
                                        }
                                    }
                                    catch
                                    {
                                    }
                                }
                            }

                            try
                            {
                                onClosed?.Invoke();
                            }
                            catch
                            {
                            }
                        }
                        catch
                        {
                        }
                        finally
                        {
                            try
                            {
                                onClosed?.Invoke();
                            }
                            catch
                            {
                            }
                        }
                    };

                    // メニューを表示位置に設定
                    wpfContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.AbsolutePoint;
                    wpfContextMenu.HorizontalOffset = x;
                    wpfContextMenu.VerticalOffset = y;

                    wpfContextMenu.IsOpen = true;
                }, System.Windows.Threading.DispatcherPriority.Normal);
            }
            catch (OperationCanceledException)
            {
                lock (_lockObject)
                {
                    _isShowingMenu = false;
                }
                onClosed?.Invoke();
            }
            catch (Exception)
            {
                lock (_lockObject)
                {
                    _isShowingMenu = false;
                }
                if (contextMenu != null)
                {
                    try
                    {
                        contextMenu.Dispose();
                    }
                    catch
                    {
                    }
                }
                onClosed?.Invoke();
            }
        }

        /// <summary>
        /// ContextMenuType設定を取得します（キャッシュ付き）
        /// </summary>
        private static ContextMenuType GetContextMenuType()
        {
            // キャッシュを確認
            lock (_cacheLock)
            {
                if (_cachedContextMenuType.HasValue)
                {
                    return _cachedContextMenuType.Value;
                }
            }

            // キャッシュがない場合は取得
            ContextMenuType result = ContextMenuType.OSStandard; // デフォルト値

            try
            {
                // App.ServicesからWindowSettingsServiceを直接取得（リフレクション不要）
                if (Application.Current is App app)
                {
                    var windowSettingsService = App.Services?.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                    if (windowSettingsService != null)
                    {
                        var settings = windowSettingsService.GetSettings();
                        result = settings.ContextMenuType;
                    }
                    else
                    {
                        // WindowSettingsServiceが利用できない場合は、設定ファイルから直接読み込む
                        result = GetContextMenuTypeFromFile();
                    }
                }
                else
                {
                    // Application.CurrentがAppでない場合も、設定ファイルから直接読み込む
                    result = GetContextMenuTypeFromFile();
                }
            }
            catch (Exception)
            {
                // エラーが発生した場合は、設定ファイルから直接読み込む
                try
                {
                    result = GetContextMenuTypeFromFile();
                }
                catch
                {
                    // それでもエラーが発生した場合は、デフォルト値を使用
                }
            }

            // ThemedShellが選択されていた場合はOSStandardに変換（テーマカラー適用のメニューは削除されたため）
            if (result == ContextMenuType.ThemedShell)
            {
                result = ContextMenuType.OSStandard;
            }

            // キャッシュに保存
            lock (_cacheLock)
            {
                _cachedContextMenuType = result;
            }

            return result;
        }

        /// <summary>
        /// 設定ファイルから直接ContextMenuTypeを読み込みます（WindowSettingsServiceが利用できない場合のフォールバック）
        /// </summary>
        private static ContextMenuType GetContextMenuTypeFromFile()
        {
            try
            {
                var appDataPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "FastExplorer");
                var settingsFilePath = Path.Combine(appDataPath, "window_settings.json");

                if (File.Exists(settingsFilePath))
                {
                    var json = File.ReadAllText(settingsFilePath);
                        var settings = JsonSerializer.Deserialize<WindowSettings>(json);
                        if (settings != null)
                        {
                            var menuType = settings.ContextMenuType;
                            // ThemedShellが選択されていた場合はOSStandardに変換
                            if (menuType == ContextMenuType.ThemedShell)
                            {
                                return ContextMenuType.OSStandard;
                            }
                            return menuType;
                        }
                }
            }
            catch (Exception)
            {
            }

            // デフォルト値
            return ContextMenuType.OSStandard;
        }

        /// <summary>
        /// ContextMenuTypeのキャッシュを無効化します（設定が変更されたときに呼び出す）
        /// </summary>
        public static void InvalidateContextMenuTypeCache()
        {
            lock (_cacheLock)
            {
                _cachedContextMenuType = null;
            }
        }

        /// <summary>
        /// 独自右クリックメニューを表示します（カスタムメニュー項目）
        /// </summary>
        private static void ShowCustomContextMenu(string[] filePaths, Window ownerWindow, int x, int y, Action? onClosed = null, System.Windows.FrameworkElement? placementTarget = null, Action? onMenuItemClicked = null, ViewModels.Pages.ExplorerViewModel? explorerViewModel = null)
        {
            // テーマカラーを取得
            var backgroundBrush = ownerWindow.TryFindResource("ApplicationBackgroundBrush") as System.Windows.Media.Brush
                ?? ownerWindow.TryFindResource("ControlFillColorDefaultBrush") as System.Windows.Media.Brush
                ?? System.Windows.Media.Brushes.White;
            var borderBrush = ownerWindow.TryFindResource("ControlStrokeColorDefaultBrush") as System.Windows.Media.Brush
                ?? System.Windows.Media.Brushes.LightGray;
            var foregroundBrush = ownerWindow.TryFindResource("TextFillColorPrimaryBrush") as System.Windows.Media.Brush
                ?? System.Windows.Media.Brushes.Black;

            // カスタムメニューを作成
            var wpfContextMenu = new WpfContextMenu
            {
                Background = backgroundBrush,
                BorderBrush = borderBrush,
                BorderThickness = new Thickness(1),
                Padding = new Thickness(4),
                MinWidth = 200,
                MaxHeight = System.Windows.SystemParameters.PrimaryScreenHeight * 0.8,
                PlacementTarget = placementTarget ?? (ownerWindow.Content as System.Windows.FrameworkElement) ?? ownerWindow,
                StaysOpen = true,
                Focusable = true,
                IsOpen = false
            };

            // MenuItemのスタイルを設定（フォントサイズ14を適用）
            var menuItemStyle = new System.Windows.Style(typeof(MenuItem));
            menuItemStyle.Setters.Add(new System.Windows.Setter(System.Windows.Controls.Control.FontSizeProperty, 14.0));
            wpfContextMenu.Resources.Add(typeof(MenuItem), menuItemStyle);

            // 現在表示中のメニューとして保存
            lock (_lockObject)
            {
                if (_isShowingMenu && _currentContextMenu != null)
                {
                    // 前のメニューを閉じる
                    try
                    {
                        var dispatcher = Application.Current?.Dispatcher;
                        if (dispatcher != null && !dispatcher.HasShutdownStarted)
                        {
                            dispatcher.Invoke(() =>
                            {
                                if (_currentContextMenu != null && _currentContextMenu.IsOpen)
                                {
                                    _currentContextMenu.IsOpen = false;
                                }
                            }, System.Windows.Threading.DispatcherPriority.Normal);
                        }
                    }
                    catch { }
                }
                _isShowingMenu = true;
                _currentContextMenu = wpfContextMenu;
            }

            // カスタムメニュー項目を追加
            // メニューの順序：開く、新規作成、圧縮、削除、プロパティ
            var firstPath = filePaths.Length > 0 ? filePaths[0] : string.Empty;
            var isZipFile = !string.IsNullOrEmpty(firstPath) && File.Exists(firstPath) && IsZipFile(firstPath);
            var isDirectory = !string.IsNullOrEmpty(firstPath) && Directory.Exists(firstPath);
            var hasFilesOrFolders = filePaths.Length > 0 && filePaths.All(p => File.Exists(p) || Directory.Exists(p));

            // 「開く」メニュー項目を一番上に追加（ファイルの場合のみ）
            // 複数ファイルが選択されている場合は、すべてのファイルを開く
            var selectedFiles = filePaths.Where(p => !string.IsNullOrEmpty(p) && File.Exists(p) && !Directory.Exists(p)).ToArray();
            if (selectedFiles.Length > 0)
            {
                // 最初のファイルの関連付け情報を使用
                var openMenuItem = CreateOpenMenuItem(selectedFiles, backgroundBrush, foregroundBrush, ownerWindow, onMenuItemClicked, wpfContextMenu);
                if (openMenuItem != null)
                {
                    wpfContextMenu.Items.Add(openMenuItem);
                }

                // 「プログラムを指定して開く」メニュー項目を追加
                var openWithMenuItem = CreateOpenWithMenuItem(selectedFiles, backgroundBrush, borderBrush, foregroundBrush, ownerWindow, onMenuItemClicked, wpfContextMenu);
                if (openWithMenuItem != null)
                {
                    wpfContextMenu.Items.Add(openWithMenuItem);
                }

                // セパレーターを追加
                wpfContextMenu.Items.Add(new System.Windows.Controls.Separator());
            }

            // 「ターミナルで開く」メニュー項目を追加（フォルダーまたはファイルが選択されている場合）
            var targetDirectory = !string.IsNullOrEmpty(firstPath)
                ? (isDirectory ? firstPath : Path.GetDirectoryName(firstPath))
                : null;
            if (!string.IsNullOrEmpty(targetDirectory) && Directory.Exists(targetDirectory))
            {
                var openTerminalMenuItem = CreateOpenTerminalMenuItem(targetDirectory, backgroundBrush, foregroundBrush, ownerWindow, onMenuItemClicked, wpfContextMenu);
                if (openTerminalMenuItem != null)
                {
                    // ファイルが選択されている場合は「開く」の下に、フォルダーが選択されている場合は最上部に追加
                    if (selectedFiles.Length > 0)
                    {
                        // ファイルが選択されている場合、「開く」の下に追加
                        var insertIndex = wpfContextMenu.Items.Count;
                        wpfContextMenu.Items.Insert(insertIndex, openTerminalMenuItem);
                    }
                    else
                    {
                        // フォルダーが選択されている場合、最上部に追加
                        wpfContextMenu.Items.Insert(0, openTerminalMenuItem);
                        wpfContextMenu.Items.Insert(1, new System.Windows.Controls.Separator());
                    }
                }
            }

            // 「タグ」サブメニュー（タグ一覧から選択して付与）
            if (hasFilesOrFolders)
            {
                var tagMenuItem = CreateTagAssignMenuItem(filePaths, backgroundBrush, borderBrush, foregroundBrush, ownerWindow, onMenuItemClicked, wpfContextMenu);
                if (tagMenuItem != null)
                {
                    wpfContextMenu.Items.Add(new System.Windows.Controls.Separator());
                    wpfContextMenu.Items.Add(tagMenuItem);
                }
            }

            // 新規作成メニュー項目（ファイルが選択されている場合は、その親ディレクトリに作成）
            // フォルダーを選択した場合は新規作成メニューを表示しない（空領域を右クリックした場合のメニューを使用）
            var parentDirectory = !string.IsNullOrEmpty(firstPath) && !isDirectory
                ? Path.GetDirectoryName(firstPath)
                : null;

            // 親ディレクトリが存在し、フォルダーが選択されていない場合のみ新規作成メニューを表示
            if (!isDirectory && !string.IsNullOrEmpty(parentDirectory) && Directory.Exists(parentDirectory))
            {
                // 新規作成メニュー（サブメニュー付き）
                var newMenuItem = new MenuItem
                {
                    // Wpf.Ui.Controls.MenuItemでは&がアクセスキーとして機能しないため、&を削除
                    Header = LocalizationHelper.GetString("New", "新規作成"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Folder24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };

                // サブメニューのスタイルを設定
                newMenuItem.SubmenuOpened += (s, e) =>
                {
                    // サブメニューが開いた後にスタイルを適用
                    Application.Current!.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                    {
                        ApplySubmenuStyle(newMenuItem, backgroundBrush, borderBrush, foregroundBrush);
                    }));
                };

                // フォルダーメニュー項目
                var newFolderMenuItem = new MenuItem
                {
                    Header = LocalizationHelper.GetString("Folder", "フォルダー"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Folder24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };
                newFolderMenuItem.Click += async (s, e) =>
                {
                    e.Handled = true;
                    onMenuItemClicked?.Invoke();
                    wpfContextMenu.IsOpen = false;

                    if (explorerViewModel != null)
                    {
                        await explorerViewModel.CreateNewFolderAsync();
                        return;
                    }

                    await Task.Run(() =>
                    {
                        try
                        {
                            // FileSystemServiceを使用してフォルダーを作成
                            var fileSystemService = App.Services?.GetService(typeof(FileSystemService)) as FileSystemService;
                            if (fileSystemService != null)
                            {
                                var folderPath = fileSystemService.CreateFolder(parentDirectory, null);
                                if (folderPath != null)
                                {
                                    Application.Current!.Dispatcher.InvokeAsync(() =>
                                    {
                                        // リフレッシュをトリガー
                                        onMenuItemClicked?.Invoke();
                                    });
                                }
                                else
                                {
                                    Application.Current!.Dispatcher.InvokeAsync(async () =>
                                    {
                                        var messageBox = new Wpf.Ui.Controls.MessageBox
                                        {
                                            Title = LocalizationHelper.GetString("Error", "エラー"),
                                            Content = LocalizationHelper.GetString("FailedToCreateFolder", "フォルダーの作成に失敗しました。"),
                                            CloseButtonText = "OK",
                                            Owner = ownerWindow
                                        };
                                        await messageBox.ShowDialogAsync();
                                    });
                                }
                            }
                            else
                            {
                                Application.Current!.Dispatcher.InvokeAsync(async () =>
                                {
                                    var messageBox = new Wpf.Ui.Controls.MessageBox
                                    {
                                        Title = LocalizationHelper.GetString("Error", "エラー"),
                                        Content = LocalizationHelper.GetString("FileSystemServiceNotAvailable", "FileSystemServiceを取得できませんでした。"),
                                        CloseButtonText = "OK",
                                        Owner = ownerWindow
                                    };
                                    await messageBox.ShowDialogAsync();
                                });
                            }
                        }
                        catch (Exception ex)
                        {
                            Application.Current!.Dispatcher.InvokeAsync(async () =>
                            {
                                var messageBox = new Wpf.Ui.Controls.MessageBox
                                {
                                    Title = LocalizationHelper.GetString("Error", "エラー"),
                                    Content = LocalizationHelper.GetString("FolderCreationError", "フォルダーの作成中にエラーが発生しました。\n{0}", ex.Message),
                                    CloseButtonText = "OK",
                                    Owner = ownerWindow
                                };
                                await messageBox.ShowDialogAsync();
                            });
                        }
                    });
                };
                newMenuItem.Items.Add(newFolderMenuItem);

                // テキストファイルメニュー項目
                var newTextFileMenuItem = new MenuItem
                {
                    Header = LocalizationHelper.GetString("TextDocument", "テキストファイル"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Document24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };
                newTextFileMenuItem.Click += async (s, e) =>
                {
                    e.Handled = true;
                    onMenuItemClicked?.Invoke();
                    wpfContextMenu.IsOpen = false;

                    if (explorerViewModel != null)
                    {
                        await explorerViewModel.CreateNewTextFileAsync();
                        return;
                    }

                    await Task.Run(() =>
                    {
                        try
                        {
                            // FileSystemServiceを使用してテキストファイルを作成
                            var fileSystemService = App.Services?.GetService(typeof(FileSystemService)) as FileSystemService;
                            if (fileSystemService != null)
                            {
                                var filePath = fileSystemService.CreateFile(parentDirectory, null);
                                if (filePath != null)
                                {
                                    Application.Current!.Dispatcher.InvokeAsync(() =>
                                    {
                                        // リフレッシュをトリガー
                                        onMenuItemClicked?.Invoke();
                                    });
                                }
                                else
                                {
                                    Application.Current!.Dispatcher.InvokeAsync(async () =>
                                    {
                                        var messageBox = new Wpf.Ui.Controls.MessageBox
                                        {
                                            Title = LocalizationHelper.GetString("Error", "エラー"),
                                            Content = LocalizationHelper.GetString("FailedToCreateTextFile", "テキストファイルの作成に失敗しました。"),
                                            CloseButtonText = "OK",
                                            Owner = ownerWindow
                                        };
                                        await messageBox.ShowDialogAsync();
                                    });
                                }
                            }
                            else
                            {
                                Application.Current!.Dispatcher.InvokeAsync(async () =>
                                {
                                    var messageBox = new Wpf.Ui.Controls.MessageBox
                                    {
                                        Title = LocalizationHelper.GetString("Error", "エラー"),
                                        Content = LocalizationHelper.GetString("FileSystemServiceNotAvailable", "FileSystemServiceを取得できませんでした。"),
                                        CloseButtonText = "OK",
                                        Owner = ownerWindow
                                    };
                                    await messageBox.ShowDialogAsync();
                                });
                            }
                        }
                        catch (Exception ex)
                        {
                            Application.Current!.Dispatcher.InvokeAsync(async () =>
                            {
                                var messageBox = new Wpf.Ui.Controls.MessageBox
                                {
                                    Title = LocalizationHelper.GetString("Error", "エラー"),
                                    Content = LocalizationHelper.GetString("TextFileCreationError", "テキストファイルの作成中にエラーが発生しました。\n{0}", ex.Message),
                                    CloseButtonText = "OK",
                                    Owner = ownerWindow
                                };
                                await messageBox.ShowDialogAsync();
                            });
                        }
                    });
                };
                newMenuItem.Items.Add(newTextFileMenuItem);

                wpfContextMenu.Items.Add(newMenuItem);
            }

            // セパレーターを追加（新規作成メニューと圧縮メニューの間）
            if (wpfContextMenu.Items.Count > 0)
            {
                wpfContextMenu.Items.Add(new System.Windows.Controls.Separator());
            }

            // 解凍メニュー項目（ZIPファイルの場合のみ）
            if (isZipFile)
            {
                var extractMenuItem = new MenuItem
                {
                    Header = LocalizationHelper.GetString("ExtractHere", "ここに展開"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Document24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };
                extractMenuItem.Click += async (s, e) =>
                {
                    e.Handled = true;
                    onMenuItemClicked?.Invoke();
                    wpfContextMenu.IsOpen = false;

                    await Task.Run(async () =>
                    {
                        try
                        {
                            if (!ExtractZipFileWithConfirmation(firstPath, Path.GetDirectoryName(firstPath) ?? string.Empty, paths =>
                                Application.Current!.Dispatcher.InvokeAsync(async () =>
                                {
                                    var dialog = new Wpf.Ui.Controls.MessageBox
                                    {
                                        Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                        Content = string.Format(LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback",
                                            "同じ名前のファイルが存在します。上書きしますか？\n\n送り側: {0}\n受け側: {1}"), firstPath, string.Join(Environment.NewLine, paths)),
                                        PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                        CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                        DefaultFocusedButton = Wpf.Ui.Controls.MessageBoxButton.Close,
                                        Owner = ownerWindow
                                    };
                                    return await dialog.ShowDialogAsync() == Wpf.Ui.Controls.MessageBoxResult.Primary;
                                }).Task.Unwrap().GetAwaiter().GetResult())) return;
                            await Application.Current!.Dispatcher.InvokeAsync(async () =>
                            {
                                var messageBox = new Wpf.Ui.Controls.MessageBox
                                {
                                    Title = LocalizationHelper.GetString("Information", "情報"),
                                    Content = LocalizationHelper.GetString("ExtractionCompleted", "展開が完了しました。"),
                                    CloseButtonText = "OK",
                                    Owner = ownerWindow
                                };
                                await messageBox.ShowDialogAsync();
                            });
                        }
                        catch (Exception ex)
                        {
                            await Application.Current!.Dispatcher.InvokeAsync(async () =>
                            {
                                var messageBox = new Wpf.Ui.Controls.MessageBox
                                {
                                    Title = LocalizationHelper.GetString("Error", "エラー"),
                                    Content = LocalizationHelper.GetString("ExtractionError", "展開中にエラーが発生しました。\n{0}", ex.Message),
                                    CloseButtonText = "OK",
                                    Owner = ownerWindow
                                };
                                await messageBox.ShowDialogAsync();
                            });
                        }
                    });
                };
                wpfContextMenu.Items.Add(extractMenuItem);
            }

            // 圧縮メニュー項目（ファイルまたはフォルダーが選択されている場合）
            if (hasFilesOrFolders && !isZipFile)
            {
                var compressMenuItem = new MenuItem
                {
                    Header = LocalizationHelper.GetString("Compress", "圧縮"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Document24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };
                compressMenuItem.Click += async (s, e) =>
                {
                    e.Handled = true;
                    onMenuItemClicked?.Invoke();
                    wpfContextMenu.IsOpen = false;

                    await Task.Run(() =>
                    {
                        try
                        {
                            var parentDir = Path.GetDirectoryName(firstPath) ?? string.Empty;
                            var baseName = Path.GetFileNameWithoutExtension(firstPath);
                            if (string.IsNullOrEmpty(baseName))
                                baseName = Path.GetFileName(firstPath);
                            var zipPath = Path.Combine(parentDir, $"{baseName}.zip");

                            // 同じ名前のファイルが存在する場合、番号を追加
                            var counter = 1;
                            while (File.Exists(zipPath))
                            {
                                zipPath = Path.Combine(parentDir, $"{baseName} ({counter}).zip");
                                counter++;
                            }

                            CompressToZip(filePaths, zipPath);
                            Application.Current!.Dispatcher.InvokeAsync(async () =>
                            {
                                var messageBox = new Wpf.Ui.Controls.MessageBox
                                {
                                    Title = LocalizationHelper.GetString("Information", "情報"),
                                    Content = LocalizationHelper.GetString("CompressionCompleted", "圧縮が完了しました。"),
                                    CloseButtonText = "OK",
                                    Owner = ownerWindow
                                };
                                await messageBox.ShowDialogAsync();
                            });
                        }
                        catch (Exception ex)
                        {
                            Application.Current!.Dispatcher.InvokeAsync(async () =>
                            {
                                var messageBox = new Wpf.Ui.Controls.MessageBox
                                {
                                    Title = LocalizationHelper.GetString("Error", "エラー"),
                                    Content = LocalizationHelper.GetString("CompressionError", "圧縮中にエラーが発生しました。\n{0}", ex.Message),
                                    CloseButtonText = "OK",
                                    Owner = ownerWindow
                                };
                                await messageBox.ShowDialogAsync();
                            });
                        }
                    });
                };
                wpfContextMenu.Items.Add(compressMenuItem);
            }

            // 削除メニュー項目（ファイルまたはフォルダーが選択されている場合）
            if (hasFilesOrFolders && explorerViewModel != null)
            {
                var deleteTargets = CaptureContextDeleteTargets(filePaths, explorerViewModel.Items);
                var deleteMenuItem = new MenuItem
                {
                    Header = LocalizationHelper.GetString("Delete", "削除"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Delete24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };
                deleteMenuItem.Click += async (s, e) =>
                {
                    e.Handled = true;
                    onMenuItemClicked?.Invoke();
                    wpfContextMenu.IsOpen = false;

                    await explorerViewModel.DeleteItemsCommand.ExecuteAsync(deleteTargets);
                };
                wpfContextMenu.Items.Add(deleteMenuItem);
            }

            // セパレーターを追加（圧縮メニューとプロパティメニューの間）
            if (wpfContextMenu.Items.Count > 0)
            {
                wpfContextMenu.Items.Add(new System.Windows.Controls.Separator());
            }

            // プロパティメニュー項目
            var propertiesMenuItem = new MenuItem
            {
                Header = LocalizationHelper.GetString("Properties", "プロパティ"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.Settings24 },
                Padding = new Thickness(8, 6, 8, 6),
                MinHeight = 32,
                Background = backgroundBrush,
                Foreground = foregroundBrush
            };
            propertiesMenuItem.Click += (s, e) =>
            {
                e.Handled = true;
                onMenuItemClicked?.Invoke();
                wpfContextMenu.IsOpen = false;

                // プロパティダイアログを開く
                try
                {
                    var firstPath = filePaths[0];
                    if (System.IO.File.Exists(firstPath) || System.IO.Directory.Exists(firstPath))
                    {
                        // PropertiesDialogを開く（リフレクションを使用）
                        var propertiesDialogType = System.Reflection.Assembly.GetAssembly(ownerWindow.GetType())
                            ?.GetType("FastExplorer.Views.Windows.PropertiesDialog");
                        if (propertiesDialogType != null)
                        {
                            var dialog = Activator.CreateInstance(propertiesDialogType, firstPath) as Window;
                            if (dialog != null)
                            {
                                dialog.Owner = ownerWindow;
                                dialog.ShowDialog();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    _ = ex; // ログ出力は不要
                }
            };
            wpfContextMenu.Items.Add(propertiesMenuItem);

            // メニューが閉じられたときの処理
            var menuOpenTime = DateTime.Now;
            wpfContextMenu.Closed += (s, e) =>
            {
                try
                {
                    lock (_lockObject)
                    {
                        _isShowingMenu = false;
                        if (_currentContextMenu == s as ContextMenu)
                        {
                            _currentContextMenu = null;
                        }
                    }
                    onClosed?.Invoke();
                }
                catch (Exception ex)
                {
                    _ = ex; // ログ出力は不要
                }
            };

            // メニューの外をクリックしたときにメニューを閉じる処理
            System.Windows.Input.MouseButtonEventHandler? closeMenuHandler = null;
            closeMenuHandler = (sender, args) =>
            {
                if (!wpfContextMenu.IsOpen)
                {
                    return;
                }

                if (args.ChangedButton == System.Windows.Input.MouseButton.Right)
                {
                    return;
                }

                var source = args.OriginalSource as DependencyObject;
                if (source != null)
                {
                    var current = source;
                    while (current != null)
                    {
                        if (current is ContextMenu || current is MenuItem)
                        {
                            return;
                        }
                        current = VisualTreeHelper.GetParent(current);
                    }
                }

                if (wpfContextMenu.IsOpen && closeMenuHandler != null)
                {
                    wpfContextMenu.IsOpen = false;
                    if (args.ChangedButton == System.Windows.Input.MouseButton.Left)
                    {
                        args.Handled = true;
                    }
                }
            };

            var mainWindow = Application.Current!.MainWindow ?? ownerWindow;
            mainWindow.PreviewMouseDown += closeMenuHandler;

            wpfContextMenu.Closed += (s, e) =>
            {
                if (closeMenuHandler != null)
                {
                    var targetWindow = Application.Current.MainWindow ?? ownerWindow;
                    targetWindow.PreviewMouseDown -= closeMenuHandler;
                }
            };

            // メニューを表示
            Application.Current!.Dispatcher.Invoke(() =>
            {
                var targetElement = placementTarget ?? (ownerWindow.Content as System.Windows.FrameworkElement) ?? ownerWindow;
                wpfContextMenu.PlacementTarget = targetElement;

                // MousePointモードを使用して、マウスの位置に自動的に表示されるようにする
                // これにより、座標変換の問題を回避し、マルチモニター環境でも正しく動作する
                wpfContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.MousePoint;

                if (ownerWindow != null)
                {
                    ownerWindow.Activate();
                    ownerWindow.Focus();
                }

                wpfContextMenu.IsOpen = true;
            }, System.Windows.Threading.DispatcherPriority.Normal);
        }

        /// <summary>
        /// テーマカラー適用のメニューを表示します（廃止済み：ThemedShellは削除されました）
        /// </summary>
        [Obsolete("ThemedShell機能は削除されました。このメソッドは使用されていません。", true)]
        private static async Task ShowContextMenuAsync(string[] filePaths, Window ownerWindow, int x, int y, Action? onClosed = null, System.Windows.FrameworkElement? placementTarget = null, Action? onMenuItemClicked = null)
        {
            FilesContextMenu? contextMenu = null;
            try
            {
                // Get context menu from Files implementation
                // UIスレッドでContextMenuを作成する必要があるため、ConfigureAwait(false)は使用しない
                contextMenu = await FilesContextMenu.GetContextMenuForFiles(filePaths, 0x00000000); // CMF_NORMAL

                if (contextMenu == null)
                {
                    lock (_lockObject)
                    {
                        _isShowingMenu = false;
                    }
                    onClosed?.Invoke();
                    return;
                }

                // UIスレッドでメニューを構築（ContextMenuはUIスレッドで作成する必要がある）
                // Invokeを使用して同期的に実行し、メニューの構築が確実に完了するまで待つ
                WpfContextMenu? wpfContextMenu = null;
                Application.Current!.Dispatcher.Invoke(() =>
                {
                    // テーマカラーを取得
                    var backgroundBrush = ownerWindow.TryFindResource("ApplicationBackgroundBrush") as System.Windows.Media.Brush
                        ?? ownerWindow.TryFindResource("ControlFillColorDefaultBrush") as System.Windows.Media.Brush
                        ?? System.Windows.Media.Brushes.White;
                    var borderBrush = ownerWindow.TryFindResource("ControlStrokeColorDefaultBrush") as System.Windows.Media.Brush
                        ?? System.Windows.Media.Brushes.LightGray;
                    var foregroundBrush = ownerWindow.TryFindResource("TextFillColorPrimaryBrush") as System.Windows.Media.Brush
                        ?? System.Windows.Media.Brushes.Black;

                    // Build WPF ContextMenu from Win32 context menu items
                    wpfContextMenu = new WpfContextMenu
                    {
                        // Filesアプリのような見た目にするためのスタイル設定（テーマカラーを使用）
                        Background = backgroundBrush,
                        BorderBrush = borderBrush,
                        BorderThickness = new Thickness(1),
                        Padding = new Thickness(4),
                        MinWidth = 200,
                        MaxHeight = System.Windows.SystemParameters.PrimaryScreenHeight * 0.8, // 画面の80%を超えないようにする
                        PlacementTarget = placementTarget ?? (ownerWindow.Content as System.Windows.FrameworkElement) ?? ownerWindow,
                        // メニューが確実に表示されるようにする設定
                        StaysOpen = true, // メニューが開いた直後に閉じるのを防ぐため、一時的にtrueに設定
                        Focusable = true, // フォーカス可能にする
                        IsOpen = false // 初期状態は閉じている
                    };

                    // 現在表示中のメニューとして保存
                    lock (_lockObject)
                    {
                        _currentContextMenu = wpfContextMenu;
                    }

                    // PreviewMouseRightButtonUpが発生してもメニューが閉じないようにする
                    // メニューが開いている間は、PreviewMouseRightButtonUpを無視する
                    wpfContextMenu.PreviewMouseRightButtonUp += (s, e) =>
                    {
                        if (wpfContextMenu.IsOpen)
                        {
                            e.Handled = true;
                        }
                    };

                    // メニュー項目実行の追跡用オブジェクトを作成
                    var invocationTracker = new MenuInvocationTracker();

                    // contextMenuとinvocationTrackerをTagに保存
                    wpfContextMenu.Tag = new Tuple<FilesContextMenu, MenuInvocationTracker>(contextMenu, invocationTracker);
                    var filesContextMenuLocal = contextMenu; // ローカル変数に保存

                    var filesContextMenu = filesContextMenuLocal;
                    if (filesContextMenu.Items is not null)
                    {
                        BuildMenuItems(wpfContextMenu.Items, filesContextMenu, filesContextMenu.Items, foregroundBrush, invocationTracker, onMenuItemClicked);
                    }

                    // メニューが閉じられたときにcontextMenuを破棄し、フラグをリセット
                    // ただし、StaysOpenがtrueの場合で、開いてから300ms以内に閉じた場合は、再オープンする
                    var menuOpenTime = DateTime.Now;
                    wpfContextMenu.Closed += async (s, e) =>
                    {
                    try
                    {
                        var timeSinceOpen = DateTime.Now - menuOpenTime;

                        // メニューが開いてから300ms以内に閉じた場合は、再オープンする
                        if (timeSinceOpen.TotalMilliseconds < 300 && wpfContextMenu.StaysOpen)
                        {
                            try
                            {
                                var dispatcher = Application.Current?.Dispatcher;
                                if (dispatcher != null && !dispatcher.HasShutdownStarted)
                                {
                                    _ = dispatcher.BeginInvoke(new Action(() =>
                                    {
                                        if (!wpfContextMenu.IsOpen)
                                        {
                                            wpfContextMenu.IsOpen = true;
                                        }
                                    }), System.Windows.Threading.DispatcherPriority.Normal);
                                }
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作がキャンセルされた場合は無視
                            }
                            catch (InvalidOperationException)
                            {
                                // Dispatcherが無効な場合は無視
                            }
                            catch (Exception ex)
                            {
                                _ = ex; // ログ出力は不要
                            }
                            return; // 再オープンする場合は、ここで処理を終了
                        }

                        // メニューが閉じる原因をデバッグするため、スタックトレースを出力（デバッグビルド時のみ）
#if DEBUG
                        // ログ出力は不要
#endif

                        lock (_lockObject)
                        {
                            _isShowingMenu = false;
                            // 現在のメニューが閉じた場合のみクリア（新しいメニューが表示されている可能性があるため）
                            if (_currentContextMenu == s as ContextMenu)
                            {
                                _currentContextMenu = null;
                            }
                        }

                        if (s is ContextMenu menu && menu.Tag is Tuple<FilesContextMenu, MenuInvocationTracker> tag)
                        {
                            var cm = tag.Item1;
                            var tracker = tag.Item2;

                            try
                            {
                                // 実行中のタスクが完了するまで待つ（最大2秒に短縮してUIの応答性を改善）
                                // ConfigureAwait(false)を使用して、UIスレッドをブロックしない
                                await tracker.WaitForCompletionAsync(TimeSpan.FromSeconds(2)).ConfigureAwait(false);
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作がキャンセルされた場合は無視
                            }
                            catch (Exception ex)
                            {
                                _ = ex; // ログ出力は不要
                            }

                            try
                            {
                                // タスク完了後に破棄
                                cm.Dispose();
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作がキャンセルされた場合は無視
                                // ログ出力は不要
                            }
                            catch (ObjectDisposedException)
                            {
                                // 既に破棄されている場合は無視
                                // ログ出力は不要
                            }
                            catch (Exception ex)
                            {
                                _ = ex; // ログ出力は不要
                            }
                            finally
                            {
                                try
                                {
                                    // UIスレッドでTagをクリア
                                    // Dispatcherが有効かどうかを確認してから呼び出す
                                    var dispatcher = Application.Current?.Dispatcher;
                                    if (dispatcher != null && !dispatcher.HasShutdownStarted)
                                    {
                                        dispatcher.Invoke(() =>
                                        {
                                            menu.Tag = null;
                                        }, System.Windows.Threading.DispatcherPriority.Background);
                                    }
                                    else
                                    {
                                        // Dispatcherが無効な場合は、直接クリア（UIスレッドでない可能性があるが、アプリケーション終了時なので問題ない）
                                        menu.Tag = null;
                                    }
                                }
                                catch (OperationCanceledException)
                                {
                                    // 操作がキャンセルされた場合は無視
                                    // ログ出力は不要
                                }
                                catch (InvalidOperationException)
                                {
                                    // Dispatcherが無効な場合は無視
                                    // ログ出力は不要
                                }
                                catch (Exception ex)
                                {
                                    _ = ex; // ログ出力は不要
                                }
                            }
                        }

                        // コールバックを呼び出す
                        try
                        {
                            onClosed?.Invoke();
                        }
                        catch (Exception ex)
                        {
                            _ = ex; // ログ出力は不要
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        // 操作がキャンセルされた場合は無視（メニューが閉じられたため）
                        // ログ出力は不要
                    }
                    catch (ObjectDisposedException)
                    {
                        // オブジェクトが破棄された場合は無視
                        // ログ出力は不要
                    }
                    catch (Exception ex)
                    {
                        // その他の例外も無視してアプリケーションをクラッシュさせない
                        _ = ex; // ログ出力は不要
                    }
                    finally
                    {
                        // 例外が発生しても、onClosedコールバックは必ず呼び出す
                        // これにより、_isShowingContextMenuフラグが確実にリセットされる
                        try
                        {
                            onClosed?.Invoke();
                        }
                        catch (Exception ex)
                        {
                            _ = ex; // ログ出力は不要
                        }
                    }
                };

                // メニューが開かれたことを確認（エラー時のフラグリセット用）
                wpfContextMenu.Opened += (s, e) =>
                {
                    // メニューが開いた直後に閉じるのを防ぐため、StaysOpenをtrueに設定（既にtrueに設定済み）

                    // メニューの外をクリックしたときにメニューを閉じる処理を追加
                    // PreviewMouseDownイベントを使用して、メニューの外をクリックしたときにメニューを閉じる
                    // ただし、右クリックの場合はメニューを閉じない（新しいメニューを開くため）
                    System.Windows.Input.MouseButtonEventHandler? closeMenuHandler = null;
                    closeMenuHandler = (sender, args) =>
                    {
                        // メニューが開いていない場合は処理しない
                        if (!wpfContextMenu.IsOpen)
                        {
                            return;
                        }

                        // 右クリックの場合はメニューを閉じない（新しいメニューを開くため）
                        if (args.ChangedButton == System.Windows.Input.MouseButton.Right)
                        {
                            return;
                        }

                        // メニューまたはメニュー項目がクリックされた場合は閉じない
                        var source = args.OriginalSource as DependencyObject;
                        if (source != null)
                        {
                            var current = source;
                            while (current != null)
                            {
                                if (current is ContextMenu || current is MenuItem)
                                {
                                    return; // メニュー内をクリックした場合は閉じない
                                }
                                current = VisualTreeHelper.GetParent(current);
                            }
                        }

                        // メニューの外をクリックした場合は閉じる
                        if (wpfContextMenu.IsOpen && closeMenuHandler != null)
                        {
                            wpfContextMenu.IsOpen = false;
                            // 左クリックの場合は、イベントを処理済みにしてListViewに伝播しないようにする
                            // これにより、ListViewが再読み込みされない
                            if (args.ChangedButton == System.Windows.Input.MouseButton.Left)
                            {
                                args.Handled = true;
                            }
                            else
                            {
                            }
                        }
                    };
                    // ownerWindowのPreviewMouseDownイベントを登録
                    // ただし、イベントが処理される前にListViewのイベントハンドラーが実行される可能性があるため、
                    // より早い段階で処理するために、Application.Current.MainWindowを使用
                    var mainWindow = Application.Current!.MainWindow ?? ownerWindow;
                    mainWindow.PreviewMouseDown += closeMenuHandler;

                    // メニューが閉じたときにイベントハンドラーを削除
                    // ただし、Closedイベントハンドラーは既に存在するため、重複しないように注意
                    // ここでは、PreviewMouseDownハンドラーの削除のみを行う
                    // ContextMenu.ClosedはRoutedEventHandler型を期待するため、RoutedEventHandlerを使用
                    System.Windows.RoutedEventHandler? closedHandler = null;
                    closedHandler = (s, e) =>
                    {
                        if (closeMenuHandler != null)
                        {
                            var mainWindow = Application.Current!.MainWindow ?? ownerWindow;
                            mainWindow.PreviewMouseDown -= closeMenuHandler;
                            // イベントハンドラーを削除
                            if (closedHandler != null)
                            {
                                wpfContextMenu.Closed -= closedHandler;
                            }
                        }
                    };
                    wpfContextMenu.Closed += closedHandler;
                };

                    // Show WPF context menu
                    // PlacementTargetを設定（メニューの表示に必要）
                    // placementTargetが指定されている場合はそれを使用し、そうでない場合はownerWindowのContentを使用
                    var targetElement = placementTarget ?? (ownerWindow.Content as System.Windows.FrameworkElement) ?? ownerWindow;
                    wpfContextMenu.PlacementTarget = targetElement;

                    // MousePointモードを使用して、マウスの位置に自動的に表示されるようにする
                    // これにより、座標変換の問題を回避し、マルチモニター環境でも正しく動作する
                    wpfContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.MousePoint;

                    // メニューを表示する前に、ウィンドウをアクティブにする
                    if (ownerWindow != null)
                    {
                        ownerWindow.Activate();
                        ownerWindow.Focus();
                    }

                    // メニューを表示
                    wpfContextMenu.IsOpen = true;
                }, System.Windows.Threading.DispatcherPriority.Normal);
                
                // メニューが正常に作成されたことを確認
                if (wpfContextMenu == null)
                {
                    lock (_lockObject)
                    {
                        _isShowingMenu = false;
                    }
                    onClosed?.Invoke();
                    return;
                }
            }
            catch (OperationCanceledException)
            {
                // 操作がキャンセルされた場合は無視
                lock (_lockObject)
                {
                    _isShowingMenu = false;
                }
                onClosed?.Invoke();
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
                lock (_lockObject)
                {
                    _isShowingMenu = false;
                }
                // エラーが発生した場合は、contextMenuを破棄
                if (contextMenu != null)
                {
                    try
                    {
                        contextMenu.Dispose();
                    }
                    catch
                    {
                        // 破棄時のエラーは無視
                    }
                }
                onClosed?.Invoke();
            }
        }

        /// <summary>
        /// メニュー項目を構築します（廃止済み：ThemedShellで使用されていました）
        /// </summary>
        [Obsolete("ThemedShell機能は削除されました。このメソッドは使用されていません。", true)]
        private static void BuildMenuItems(ItemCollection items, FilesContextMenu contextMenu, List<Win32ContextMenuItem> menuItems, System.Windows.Media.Brush? foregroundBrush = null, MenuInvocationTracker? invocationTracker = null, Action? onMenuItemClicked = null)
        {
            foreach (var menuItem in menuItems)
            {
                // MFT_SEPARATOR = 0x00000800
                if ((menuItem.Type & 0x00000800) != 0)
                {
                    items.Add(new System.Windows.Controls.Separator());
                }
                else
                {
                    // Filesアプリのような見た目にする
                    // TextBlockを使用する場合、&はアクセスキーとして機能せず、そのまま表示されるため削除する
                    var labelText = menuItem.Label?.Replace("&", "") ?? "";
                    var headerPanel = new StackPanel
                    {
                        Orientation = Orientation.Horizontal,
                        Background = System.Windows.Media.Brushes.Transparent // ヒットテストを改善するために透明背景を設定
                    };

                    // Add spacer first to maintain alignment (icon will be loaded asynchronously)
                    var iconContainer = new System.Windows.Controls.Border
                    {
                        Width = 16,
                        Height = 16,
                        Margin = new Thickness(8, 0, 12, 0),
                        Background = System.Windows.Media.Brushes.Transparent
                    };
                    headerPanel.Children.Add(iconContainer);

                    // Load icon asynchronously after menu is displayed (lazy loading)
                    if (menuItem.Icon != null && menuItem.Icon.Length > 0)
                    {
                        var iconData = menuItem.Icon; // Capture for closure
                        _ = Task.Run(() =>
                        {
                            try
                            {
                                using var ms = new MemoryStream(iconData);
                                var bitmap = new BitmapImage();
                                bitmap.BeginInit();
                                bitmap.StreamSource = ms;
                                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                                bitmap.EndInit();
                                bitmap.Freeze();

                                // UIスレッドでアイコンを設定
                                Application.Current.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
                                {
                                    try
                                    {
                                        // スペーサーのMarginを取得してアイコンに適用
                                        var iconMargin = iconContainer.Margin;
                                        var icon = new System.Windows.Controls.Image
                                        {
                                            Source = bitmap,
                                            Width = 16,
                                            Height = 16,
                                            Margin = iconMargin, // スペーサーと同じMarginを設定
                                            VerticalAlignment = VerticalAlignment.Center
                                        };

                                        // スペーサーをアイコンに置き換え
                                        var index = headerPanel.Children.IndexOf(iconContainer);
                                        if (index >= 0)
                                        {
                                            headerPanel.Children.RemoveAt(index);
                                            headerPanel.Children.Insert(index, icon);
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        _ = ex; // ログ出力は不要
                                    }
                                }));
                            }
                            catch (Exception ex)
                            {
                                _ = ex; // ログ出力は不要
                            }
                        });
                    }

                    headerPanel.Children.Add(new TextBlock
                    {
                        Text = labelText,
                        VerticalAlignment = VerticalAlignment.Center,
                        FontSize = 14,
                        Foreground = foregroundBrush
                    });

                    var wpfMenuItem = new MenuItem
                    {
                        Header = headerPanel,
                        Padding = new Thickness(8, 6, 8, 6),
                        MinHeight = 32,
                        Foreground = foregroundBrush, // ダークモード対応のためForegroundを設定
                        Tag = contextMenu // contextMenuをTagに保存して、後でアクセスできるようにする
                    };

                    // Handle submenu
                    if (menuItem.SubItems != null && menuItem.SubItems.Count > 0)
                    {
                        // Load submenu asynchronously (fire and forget)
                        _ = LoadSubMenuAsync(wpfMenuItem, contextMenu, menuItem.SubItems, foregroundBrush, invocationTracker, onMenuItemClicked);
                    }
                    else
                    {
                        // Set command to invoke menu item (Filesと同じ動作)
                        var menuItemCopy = menuItem; // Capture for closure
                        wpfMenuItem.Click += async (s, e) =>
                        {
                            try
                            {
                                e.Handled = true;

                                // メニュー項目がクリックされたことを通知
                                onMenuItemClicked?.Invoke();

                                // メニューをすぐに閉じる
                                if (s is MenuItem item)
                                {
                                    var contextMenu = item.Parent as ContextMenu ??
                                        (item.Parent as MenuItem)?.Parent as ContextMenu;
                                    if (contextMenu != null)
                                    {
                                        contextMenu.IsOpen = false;
                                    }
                                }

                                // メニュー項目の実行
                                if (s is MenuItem menuItem && menuItem.Tag is FilesContextMenu cm)
                                {
                                    // 非同期処理をバックグラウンドで実行（UI ブロッキングを回避）
                                    // Fire-and-Forgetパターンで実行し、UIスレッドに影響を与えない
                                    var invokeTask = Task.Run(async () =>
                                    {
                                        try
                                        {
                                            await InvokeShellMenuItemAsync(cm, menuItemCopy).ConfigureAwait(false);
                                        }
                                        catch
                                        {
                                            // 例外はInvokeShellMenuItemAsync内で処理されるため、ここでは無視
                                        }
                                    });

                                    // 実行中のタスクを追跡
                                    if (invocationTracker != null)
                                    {
                                        invocationTracker.AddTask(invokeTask);
                                    }
                                }
                            }
                            catch (ObjectDisposedException)
                            {
                                // contextMenuが既に破棄されている場合は無視
                                // ログ出力は不要
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作がキャンセルされた場合は無視
                                // ログ出力は不要
                            }
                            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
                            {
                                // COM例外やアクセス権限例外は無視
                                _ = ex; // ログ出力は不要
                            }
                            catch (Exception ex)
                            {
                                // その他の予期しない例外も無視してアプリケーションをクラッシュさせない
                                _ = ex; // ログ出力は不要
                            }
                        };
                    }

                    items.Add(wpfMenuItem);
                }
            }
        }

        /// <summary>
        /// サブメニューを非同期で読み込みます（廃止済み：ThemedShellで使用されていました）
        /// </summary>
        [Obsolete("ThemedShell機能は削除されました。このメソッドは使用されていません。", true)]
        private static async Task LoadSubMenuAsync(MenuItem parentMenuItem, FilesContextMenu contextMenu, List<Win32ContextMenuItem> subItems, System.Windows.Media.Brush? foregroundBrush = null, MenuInvocationTracker? invocationTracker = null, Action? onMenuItemClicked = null)
        {
            try
            {
                // Load submenu if needed
                var loadResult = await contextMenu.LoadSubMenu(subItems);
                if (!loadResult)
                {
                    return;
                }

                // テーマカラーを取得（親メニューから継承）
                if (foregroundBrush == null)
                {
                    foregroundBrush = Application.Current.TryFindResource("TextFillColorPrimaryBrush") as System.Windows.Media.Brush
                        ?? System.Windows.Media.Brushes.Black;
                }

                // Build submenu items
                foreach (var subItem in subItems)
                {
                    // MFT_SEPARATOR = 0x00000800
                    if ((subItem.Type & 0x00000800) != 0)
                    {
                        parentMenuItem.Items.Add(new System.Windows.Controls.Separator());
                    }
                    else
                    {
                        // Filesアプリのような見た目にする
                        // TextBlockを使用する場合、&はアクセスキーとして機能せず、そのまま表示されるため削除する
                        var subLabelText = subItem.Label?.Replace("&", "") ?? "";
                        var subHeaderPanel = new StackPanel
                        {
                            Orientation = Orientation.Horizontal,
                            Background = System.Windows.Media.Brushes.Transparent // ヒットテストを改善するために透明背景を設定
                        };

                        // Add spacer first to maintain alignment (icon will be loaded asynchronously)
                        var subIconContainer = new System.Windows.Controls.Border
                        {
                            Width = 16,
                            Height = 16,
                            Margin = new Thickness(8, 0, 12, 0),
                            Background = System.Windows.Media.Brushes.Transparent
                        };
                        subHeaderPanel.Children.Add(subIconContainer);

                        // Load icon asynchronously after menu is displayed (lazy loading)
                        if (subItem.Icon != null && subItem.Icon.Length > 0)
                        {
                            var subIconData = subItem.Icon; // Capture for closure
                            _ = Task.Run(() =>
                            {
                                try
                                {
                                    using var ms = new MemoryStream(subIconData);
                                    var bitmap = new BitmapImage();
                                    bitmap.BeginInit();
                                    bitmap.StreamSource = ms;
                                    bitmap.CacheOption = BitmapCacheOption.OnLoad;
                                    bitmap.EndInit();
                                    bitmap.Freeze();

                                    // UIスレッドでアイコンを設定
                                    Application.Current.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
                                    {
                                        try
                                        {
                                            // スペーサーのMarginを取得してアイコンに適用
                                            var subIconMargin = subIconContainer.Margin;
                                            var icon = new System.Windows.Controls.Image
                                            {
                                                Source = bitmap,
                                                Width = 16,
                                                Height = 16,
                                                Margin = subIconMargin, // スペーサーと同じMarginを設定
                                                VerticalAlignment = VerticalAlignment.Center
                                            };

                                            // スペーサーをアイコンに置き換え
                                            var index = subHeaderPanel.Children.IndexOf(subIconContainer);
                                            if (index >= 0)
                                            {
                                                subHeaderPanel.Children.RemoveAt(index);
                                                subHeaderPanel.Children.Insert(index, icon);
                                            }
                                        }
                                        catch (Exception ex)
                                        {
                                            _ = ex; // ログ出力は不要
                                        }
                                    }));
                                }
                                catch (Exception ex)
                                {
                                    _ = ex; // ログ出力は不要
                                }
                            });
                        }

                        subHeaderPanel.Children.Add(new TextBlock
                        {
                            Text = subLabelText,
                            VerticalAlignment = VerticalAlignment.Center,
                            FontSize = 14,
                            Foreground = foregroundBrush
                        });

                        var wpfSubMenuItem = new MenuItem
                        {
                            Header = subHeaderPanel,
                            Padding = new Thickness(8, 6, 8, 6),
                            MinHeight = 32,
                            Foreground = foregroundBrush, // ダークモード対応のためForegroundを設定
                            Tag = contextMenu // contextMenuをTagに保存して、後でアクセスできるようにする
                        };

                        // Handle nested submenu
                        if (subItem.SubItems != null && subItem.SubItems.Count > 0)
                        {
                            // Load nested submenu asynchronously (fire and forget)
                            _ = LoadSubMenuAsync(wpfSubMenuItem, contextMenu, subItem.SubItems, foregroundBrush, invocationTracker, onMenuItemClicked);
                        }
                        else
                        {
                            // Set command to invoke menu item (Filesと同じ動作)
                            var subItemCopy = subItem; // Capture for closure
                            wpfSubMenuItem.Click += async (s, e) =>
                            {
                                try
                                {
                                    e.Handled = true;

                                    // メニュー項目がクリックされたことを通知
                                    onMenuItemClicked?.Invoke();

                                    // メニューをすぐに閉じる
                                    if (s is MenuItem item)
                                    {
                                        var contextMenu = item.Parent as ContextMenu ??
                                            (item.Parent as MenuItem)?.Parent as ContextMenu;
                                        if (contextMenu != null)
                                        {
                                            contextMenu.IsOpen = false;
                                        }
                                    }

                                    // メニュー項目の実行
                                    if (s is MenuItem menuItem && menuItem.Tag is FilesContextMenu cm)
                                    {
                                        // 非同期処理をバックグラウンドで実行（UI ブロッキングを回避）
                                        // Fire-and-Forgetパターンで実行し、UIスレッドに影響を与えない
                                        var invokeTask = Task.Run(async () =>
                                        {
                                            try
                                            {
                                                await InvokeShellMenuItemAsync(cm, subItemCopy).ConfigureAwait(false);
                                            }
                                            catch
                                            {
                                                // 例外はInvokeShellMenuItemAsync内で処理されるため、ここでは無視
                                            }
                                        });

                                        // 実行中のタスクを追跡
                                        if (invocationTracker != null)
                                        {
                                            invocationTracker.AddTask(invokeTask);
                                        }
                                    }
                                }
                                catch (ObjectDisposedException)
                                {
                                    // contextMenuが既に破棄されている場合は無視
                                    // ログ出力は不要
                                }
                                catch (OperationCanceledException)
                                {
                                    // 操作がキャンセルされた場合は無視
                                    // ログ出力は不要
                                }
                                catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
                                {
                                    // COM例外やアクセス権限例外は無視
                                    _ = ex; // ログ出力は不要
                                }
                                catch (Exception ex)
                                {
                                    // その他の予期しない例外も無視してアプリケーションをクラッシュさせない
                                    _ = ex; // ログ出力は不要
                                }
                            };
                        }

                        parentMenuItem.Items.Add(wpfSubMenuItem);
                    }
                }
            }
            catch (OperationCanceledException)
            {
                // 操作がキャンセルされた場合は無視
                // ログ出力は不要
            }
            catch (ObjectDisposedException)
            {
                // contextMenuが既に破棄されている場合は無視
                // ログ出力は不要
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
            }
        }

        /// <summary>
        /// サブメニューのスタイルを適用します
        /// </summary>
        private static void ApplySubmenuStyle(MenuItem menuItem, System.Windows.Media.Brush backgroundBrush, System.Windows.Media.Brush borderBrush, System.Windows.Media.Brush foregroundBrush)
        {
            // サブメニューのPopupを取得
            var popup = FindVisualChild<System.Windows.Controls.Primitives.Popup>(menuItem);
            if (popup != null && popup.Child is System.Windows.FrameworkElement popupChild)
            {
                // Popup内のBorderを探してスタイルを適用
                var border = FindVisualChild<System.Windows.Controls.Border>(popupChild);
                if (border != null)
                {
                    border.Background = backgroundBrush;
                    border.BorderBrush = borderBrush;
                    border.BorderThickness = new Thickness(1);
                    border.CornerRadius = new CornerRadius(8);
                    border.Effect = new System.Windows.Media.Effects.DropShadowEffect
                    {
                        BlurRadius = 18,
                        Opacity = 0.8,
                        ShadowDepth = 0,
                        Color = System.Windows.Media.Color.FromArgb(0x40, 0x00, 0x00, 0x00)
                    };
                }
            }
        }

        /// <summary>
        /// ビジュアルツリーから指定された型の子要素を検索します
        /// </summary>
        private static T? FindVisualChild<T>(System.Windows.DependencyObject parent) where T : System.Windows.DependencyObject
        {
            if (parent == null)
                return null;

            for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
                if (child is T result)
                    return result;

                var childOfChild = FindVisualChild<T>(child);
                if (childOfChild != null)
                    return childOfChild;
            }

            return null;
        }

        /// <summary>
        /// Filesアプリと同じ動作でシェルメニュー項目を実行します
        /// </summary>
        private static async Task InvokeShellMenuItemAsync(FilesContextMenu contextMenu, Win32ContextMenuItem menuItem)
        {
            if (menuItem == null || contextMenu == null)
            {
                return;
            }

            try
            {
                var menuId = menuItem.ID;
                if (menuId < 0)
                {
                    return;
                }

                var verb = menuItem.CommandString;
                var firstPath = contextMenu.ItemsPath?.FirstOrDefault();

                // タイムアウト付きで実行（最大30秒）
                var invokeTask = verb switch
                {
                    "install" => contextMenu.InvokeItem(menuId),
                    "installAllUsers" => contextMenu.InvokeItem(menuId),
                    "mount" => contextMenu.InvokeItem(menuId),
                    "format" => contextMenu.InvokeItem(menuId),
                    "Windows.PowerShell.Run" => contextMenu.InvokeItem(
                        menuId,
                        !string.IsNullOrEmpty(firstPath) && firstPath.EndsWith(".ps1", StringComparison.OrdinalIgnoreCase)
                            ? System.IO.Path.GetDirectoryName(firstPath)
                            : null),
                    _ => contextMenu.InvokeItem(menuId)
                };

                try
                {
                    // タイムアウト付きで待機（最大30秒）
                    // ConfigureAwait(false)を使用して、同期コンテキストに戻らないようにする（UIブロッキングを回避）
                    var timeoutTask = Task.Delay(TimeSpan.FromSeconds(30));
                    var completedTask = await Task.WhenAny(invokeTask, timeoutTask).ConfigureAwait(false);

                    if (completedTask == timeoutTask)
                    {
                        return;
                    }

                    // 結果を取得（例外が発生している可能性があるため、awaitして例外をキャッチ）
                    // invokeTaskが既に完了している場合、awaitは即座に完了する
                    // ConfigureAwait(false)を使用して、同期コンテキストに戻らないようにする
                    await invokeTask.ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    // 操作がキャンセルされた場合は無視（contextMenuが破棄された場合など）
                    return;
                }
            }
            catch (ObjectDisposedException)
            {
                // contextMenuが既に破棄されている場合は無視
            }
            catch (OperationCanceledException)
            {
                // 操作がキャンセルされた場合は無視（contextMenuが破棄された場合など）
            }
            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
            {
                // COM例外やアクセス権限例外は無視
                _ = ex; // ログ出力は不要
            }
            catch (Exception ex)
            {
                // その他の予期しない例外も無視してアプリケーションをクラッシュさせない
                _ = ex; // ログ出力は不要
            }
        }

        private static MenuItem CreateTagAssignMenuItem(
            string[] filePaths,
            System.Windows.Media.Brush backgroundBrush,
            System.Windows.Media.Brush borderBrush,
            System.Windows.Media.Brush foregroundBrush,
            Window ownerWindow,
            Action? onMenuItemClicked,
            WpfContextMenu wpfContextMenu)
        {
            var tagMenuItem = new MenuItem
            {
                Header = LocalizationHelper.GetString("Tags", "タグ"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.Pin24 },
                Padding = new Thickness(8, 6, 8, 6),
                MinHeight = 32,
                Background = backgroundBrush,
                Foreground = foregroundBrush
            };

            // ★サブメニューが開くためには Items が1つ以上必要
            // （Items が空だと SubmenuOpened が発火せず、動的生成できない）
            tagMenuItem.Items.Add(new MenuItem
            {
                Header = LocalizationHelper.GetString("Loading", "読み込み中..."),
                Padding = new Thickness(8, 6, 8, 6),
                MinHeight = 32,
                Background = backgroundBrush,
                Foreground = foregroundBrush,
                IsEnabled = false
            });

            // サブメニューのスタイルを適用
            tagMenuItem.SubmenuOpened += (s, e) =>
            {
                Application.Current!.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                {
                    ApplySubmenuStyle(tagMenuItem, backgroundBrush, borderBrush, foregroundBrush);
                }));
            };

            // サブメニューは都度作り直し（タグ一覧が更新され得るため）
            tagMenuItem.SubmenuOpened += async (s, e) =>
            {
                tagMenuItem.Items.Clear();

                // 先に「読み込み中…」を出す（体感改善）
                var loading = new MenuItem
                {
                    Header = LocalizationHelper.GetString("Loading", "読み込み中..."),
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush,
                    IsEnabled = false
                };
                tagMenuItem.Items.Add(loading);

                IReadOnlyList<TagKeyDto> tagKeys = Array.Empty<TagKeyDto>();
                try
                {
                    tagKeys = await Task.Run(async () =>
                    {
                        var dbPath = DbInitializer.GetDbPath();
                        if (!File.Exists(dbPath))
                            return (IReadOnlyList<TagKeyDto>)Array.Empty<TagKeyDto>();

                        await using var conn = new SqliteConnection($"Data Source={dbPath}");
                        await conn.OpenAsync().ConfigureAwait(false);
                        return await TagKeysRepository.GetAllTagKeysAsync(conn).ConfigureAwait(false);
                    }).ConfigureAwait(false);
                }
                catch
                {
                    tagKeys = Array.Empty<TagKeyDto>();
                }

                await Application.Current!.Dispatcher.InvokeAsync(() =>
                {
                    tagMenuItem.Items.Clear();

                    if (tagKeys.Count == 0)
                    {
                        tagMenuItem.Items.Add(new MenuItem
                        {
                            Header = LocalizationHelper.GetString("NoTags", "タグなし"),
                            Padding = new Thickness(8, 6, 8, 6),
                            MinHeight = 32,
                            Background = backgroundBrush,
                            Foreground = foregroundBrush,
                            IsEnabled = false
                        });
                        return;
                    }

                    foreach (var t in tagKeys)
                    {
                        var iconBrush = TryParseBrush(t.color) ?? foregroundBrush;
                        var sub = new MenuItem
                        {
                            Header = t.displayName,
                            Padding = new Thickness(8, 6, 8, 6),
                            MinHeight = 32,
                            Background = backgroundBrush,
                            Foreground = foregroundBrush,
                            Tag = t.key,
                            Icon = new FluentIconElement
                            {
                                FontSize = 16,
                                Foreground = iconBrush,
                                Icon = FluentIcons.Common.Icon.Tag,
                                IconVariant = FluentIcons.Common.IconVariant.Filled
                            }
                        };

                        sub.Click += async (_, args) =>
                        {
                            args.Handled = true;
                            onMenuItemClicked?.Invoke();
                            wpfContextMenu.IsOpen = false;

                            var tagKey = t.key;
                            var paths = filePaths
                                .Where(p => !string.IsNullOrWhiteSpace(p))
                                .Select(p => p.Trim().Trim('"'))
                                .Distinct(StringComparer.OrdinalIgnoreCase)
                                .ToArray();

                            try
                            {
                                await Task.Run(async () =>
                                {
                                    var dbPath = DbInitializer.GetDbPath();
                                    if (!File.Exists(dbPath))
                                        return;

                                    await using var conn = new SqliteConnection($"Data Source={dbPath}");
                                    await conn.OpenAsync().ConfigureAwait(false);

                                    await using var tx = (SqliteTransaction)await conn.BeginTransactionAsync().ConfigureAwait(false);
                                    foreach (var p in paths)
                                    {
                                        // 既に付いているなら解除、付いていないなら付与（トグル動作）
                                        var hasTag = await TagAssignmentsRepository.HasTagAsync(conn, p, tagKey, tx).ConfigureAwait(false);
                                        if (hasTag)
                                            await TagAssignmentsRepository.UnassignTagAsync(conn, p, tagKey, tx).ConfigureAwait(false);
                                        else
                                            await TagAssignmentsRepository.AssignTagAsync(conn, p, tagKey, tx).ConfigureAwait(false);
                                    }
                                    await tx.CommitAsync().ConfigureAwait(false);
                                }).ConfigureAwait(false);
                            }
                            catch
                            {
                                // 失敗してもUIは落とさない
                                return;
                            }

                            // タグ表示更新（FileSystemWatcherでは反映されないため通知）
                            try
                            {
                                Application.Current?.Dispatcher.Invoke(() =>
                                {
                                    TagAssignmentsChangeNotifier.NotifyTagAssignmentsChanged();
                                });
                            }
                            catch
                            {
                            }
                        };

                        tagMenuItem.Items.Add(sub);
                    }

                    // Items を差し替えると Popup テンプレートが再生成されることがあるため、
                    // ここでもう一度サブメニューのスタイルを適用してテーマカラーを維持する。
                    Application.Current.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                    {
                        ApplySubmenuStyle(tagMenuItem, backgroundBrush, borderBrush, foregroundBrush);
                    }));
                }, System.Windows.Threading.DispatcherPriority.Background);
            };

            return tagMenuItem;
        }

        private static System.Windows.Media.Brush? TryParseBrush(string? colorHex)
        {
            if (string.IsNullOrWhiteSpace(colorHex))
                return null;

            try
            {
                var obj = System.Windows.Media.ColorConverter.ConvertFromString(colorHex);
                if (obj is System.Windows.Media.Color c)
                {
                    var b = new System.Windows.Media.SolidColorBrush(c);
                    b.Freeze();
                    return b;
                }
            }
            catch
            {
            }
            return null;
        }

        /// <summary>
        /// ZIPファイルかどうかを判定します
        /// </summary>
        private static bool IsZipFile(string filePath)
        {
            try
            {
                var extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension == ".zip")
                {
                    // ファイルのマジックナンバーを確認
                    using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read))
                    {
                        if (fileStream.Length < 4)
                            return false;

                        var header = new byte[4];
                        var bytesRead = fileStream.Read(header, 0, 4);
                        if (bytesRead < 4)
                            return false;
                        // ZIPファイルのマジックナンバーは "PK" (0x50 0x4B)
                        return header[0] == 0x50 && header[1] == 0x4B;
                    }
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        private static DeleteTarget[] CaptureContextDeleteTargets(IEnumerable<string> paths, IEnumerable<FileSystemItem> items)
        {
            var targets = new HashSet<string>(paths.Where(p => !string.IsNullOrWhiteSpace(p)), StringComparer.OrdinalIgnoreCase);
            return DeleteTarget.Capture(items.Where(item => targets.Contains(item.FullPath)));
        }

        /// <summary>
        /// ZIPファイルを展開します
        /// </summary>
        private static void ExtractZipFile(string zipPath, string extractToPath)
        {
            using var archive = SharpCompress.Archives.Zip.ZipArchive.OpenArchive(zipPath);
            ExtractZipArchive(archive, extractToPath);
        }

        private static bool ExtractZipFileWithConfirmation(string zipPath, string extractToPath, Func<string[], bool> confirm)
        {
            using var archive = SharpCompress.Archives.Zip.ZipArchive.OpenArchive(zipPath);
            return ExtractZipArchiveCore(archive, extractToPath, confirm);
        }

        private static void ExtractZipArchive(SharpCompress.Archives.IArchive archive, string extractToPath)
            => ExtractZipArchiveCore(archive, extractToPath, null);

        private static bool ExtractZipArchiveCore(SharpCompress.Archives.IArchive archive, string extractToPath, Func<string[], bool>? confirm)
        {
            var extractionRoot = Path.TrimEndingDirectorySeparator(Path.GetFullPath(extractToPath));
            var rootPrefix = Path.EndsInDirectorySeparator(extractionRoot)
                ? extractionRoot : extractionRoot + Path.DirectorySeparatorChar;
            {
                // Validate every entry before writing any files.
                var entries = archive.Entries.Where(e => e.Key is not null).Select(entry =>
                {
                    var key = entry.Key!.Replace('/', Path.DirectorySeparatorChar);
                    if (Path.IsPathRooted(key) || key.Contains(':'))
                        throw new InvalidDataException("ZIP entry contains an absolute path.");
                    if (key.Split(Path.DirectorySeparatorChar).Any(segment =>
                        segment != "." && segment != ".." && (segment.EndsWith('.') || segment.EndsWith(' '))))
                        throw new InvalidDataException("ZIP entry contains an ambiguous Windows path.");
                    var destination = Path.GetFullPath(Path.Combine(extractionRoot, key));
                    if (!destination.StartsWith(rootPrefix, StringComparison.OrdinalIgnoreCase) &&
                        !(entry.IsDirectory && string.Equals(destination, extractionRoot, StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidDataException("ZIP entry is outside the extraction directory.");
                    return (Entry: entry, Destination: destination);
                }).ToArray();

                // Windowsで同じ名前になる複数の内容を、順番に上書きして失わない。
                var destinations = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
                foreach (var (entry, destination) in entries)
                {
                    var path = Path.TrimEndingDirectorySeparator(destination);
                    if (destinations.TryGetValue(path, out var directory) && !(directory && entry.IsDirectory))
                        throw new InvalidDataException("ZIP entries have conflicting destination paths.");
                    destinations[path] = entry.IsDirectory;
                    if ((entry.IsDirectory && File.Exists(path)) || (!entry.IsDirectory && Directory.Exists(path)))
                        throw new InvalidDataException("ZIP entry conflicts with an existing file or directory.");
                }
                foreach (var (_, destination) in entries)
                {
                    for (var parent = Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(destination)); parent != null; parent = Path.GetDirectoryName(parent))
                    {
                        if ((destinations.TryGetValue(parent, out var directory) && !directory) || File.Exists(parent))
                            throw new InvalidDataException("ZIP entry has a file as its parent directory.");
                        if (parent.Equals(extractionRoot, StringComparison.OrdinalIgnoreCase)) break;
                    }
                }

                foreach (var (entry, destinationPath) in entries)
                {
                    // Existing junctions and symbolic links must not redirect writes outside the root.
                    for (string? current = destinationPath; current is not null; current = Path.GetDirectoryName(current))
                    {
                        try
                        {
                            if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
                                throw new InvalidDataException("ZIP extraction through a symbolic link is not allowed.");
                        }
                        catch (FileNotFoundException) { }
                        catch (DirectoryNotFoundException) { }
                        if (string.Equals(current, extractionRoot, StringComparison.OrdinalIgnoreCase))
                            break;
                    }
                }
                FileTransfer.EnsureNoReparseAncestors(extractionRoot);
                var publications = entries.Where(e => !e.Entry.IsDirectory).ToDictionary(
                    e => e.Destination, e => new FilePublication(e.Destination, overwrite: true), StringComparer.OrdinalIgnoreCase);
                // 確認前に版を記録し、ダイアログ中の保存も後段の検証で保護する。
                var overwrites = publications.Keys.Where(File.Exists).ToArray();
                if (overwrites.Length > 0 && confirm != null && !confirm(overwrites)) return false;
                Directory.CreateDirectory(extractionRoot);
                var stagingRoot = Path.Combine(extractionRoot, ".fastexplorer-extract-" + Guid.NewGuid() + ".tmp");
                Directory.CreateDirectory(stagingRoot);
                var prepared = new List<(string Staging, string Destination)>();
                try
                {
                    // 後半の破損で前半の既存ファイルを失わないよう、全件を検証してから公開する。
                    foreach (var (entry, destinationPath) in entries)
                    {
                        if (entry.IsDirectory) continue;
                        var staging = Path.Combine(stagingRoot, prepared.Count.ToString());
                        // ストリームを開くとライブラリの値がローカルヘッダーで更新されるため、
                        // ZIPの中央ディレクトリに記録されたCRCを先に保存する。
                        var expectedCrc = entry.Crc;
                        using (var entryStream = entry.OpenEntryStream())
                        using (var fileStream = new FileStream(staging, FileMode.CreateNew, FileAccess.Write))
                        {
                            var crc = new SharpCompress.Compressors.Deflate.CRC32().GetCrc32AndCopy(entryStream, fileStream);
                            if (fileStream.Length != entry.Size)
                                throw new InvalidDataException("ZIP entry did not expand to its declared size.");
                            if (crc != expectedCrc)
                                throw new InvalidDataException("ZIP entry CRC does not match its contents.");
                        }
                        prepared.Add((staging, destinationPath));
                    }
                    // 後続の保存先が変更されていた場合も、先頭からの部分上書きを始めない。
                    foreach (var publication in publications.Values) publication.EnsureUnchanged();
                    foreach (var (entry, destination) in entries)
                    {
                        FileTransfer.EnsureNoReparseAncestors(destination);
                        Directory.CreateDirectory(entry.IsDirectory ? destination : Path.GetDirectoryName(destination)!);
                    }
                    foreach (var (staging, destination) in prepared)
                    {
                        FileTransfer.EnsureNoReparseAncestors(destination);
                        publications[destination].Publish(staging);
                    }
                }
                finally
                {
                    FileTransfer.DeleteTemporaryDirectory(stagingRoot);
                }
                return true;
            }
        }

        /// <summary>
        /// ファイルまたはフォルダーをZIPファイルに圧縮します
        /// </summary>
        private static void CompressToZip(string[] paths, string zipPath)
        {
            zipPath = Path.GetFullPath(zipPath);
            // 元から存在する番号付きの名前を、衝突回避用の名前で奪わない。
            var reservedNames = paths.Select(path => Path.GetFileName(Path.TrimEndingDirectorySeparator(Path.GetFullPath(path))))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string GetArchiveName(string path, bool isDirectory)
            {
                var name = Path.GetFileName(Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)));
                if (string.IsNullOrEmpty(name)) throw new IOException("圧縮する項目名を取得できません。");
                if (usedNames.Add(name)) return name;
                var extension = isDirectory ? string.Empty : Path.GetExtension(name);
                var stem = name[..^extension.Length];
                for (int counter = 1; ; counter++)
                {
                    var candidate = $"{stem} ({counter}){extension}";
                    if (!reservedNames.Contains(candidate) && usedNames.Add(candidate)) return candidate;
                }
            }
            var staging = Path.Combine(Path.GetDirectoryName(zipPath)!, ".fastexplorer-zip-" + Guid.NewGuid() + ".tmp");
            try
            {
                using (var fileStream = new FileStream(staging, FileMode.CreateNew, FileAccess.Write))
                using (var archive = new ZipArchive(fileStream, ZipArchiveMode.Create))
                {
                    foreach (var path in paths)
                    {
                        if (File.Exists(path))
                        {
                            using var source = File.OpenRead(path);
                            using var entry = archive.CreateEntry(GetArchiveName(path, isDirectory: false), CompressionLevel.Optimal).Open();
                            source.CopyTo(entry);
                        }
                        else if (Directory.Exists(path))
                        {
                            var dirName = GetArchiveName(path, isDirectory: true);
                            AddDirectoryToArchive(archive, path, dirName);
                        }
                        else
                        {
                            throw new FileNotFoundException("圧縮元が見つかりません。", path);
                        }
                    }
                }
                // ZIPの終端情報まで書き終わってから公開し、既存項目は上書きしない。
                File.Move(staging, zipPath, overwrite: false);
            }
            finally
            {
                if (File.Exists(staging)) File.Delete(staging);
            }
        }

        /// <summary>
        /// ファイルの拡張子から関連付けられたプログラム名を取得します
        /// </summary>
        private static string? GetAssociatedProgramName(string filePath)
        {
            try
            {
                var extension = Path.GetExtension(filePath);
                if (string.IsNullOrEmpty(extension))
                    return null;

                // レジストリから関連付け情報を取得
                using (var key = Registry.ClassesRoot.OpenSubKey(extension))
                {
                    if (key == null)
                        return null;

                    var progId = key.GetValue(null) as string;
                    if (string.IsNullOrEmpty(progId))
                        return null;

                    // プログラムIDから表示名を取得
                    using (var progIdKey = Registry.ClassesRoot.OpenSubKey(progId))
                    {
                        if (progIdKey == null)
                            return null;

                        var displayName = progIdKey.GetValue(null) as string;
                        if (!string.IsNullOrEmpty(displayName))
                            return displayName;

                        // 表示名が取得できない場合は、デフォルトのプログラムを取得
                        using (var shellKey = progIdKey.OpenSubKey("shell\\open\\command"))
                        {
                            if (shellKey == null)
                                return null;

                            var command = shellKey.GetValue(null) as string;
                            if (!string.IsNullOrEmpty(command))
                            {
                                // コマンドラインから実行ファイル名を抽出
                                var exePath = command.Trim('"').Split(' ')[0];
                                if (File.Exists(exePath))
                                {
                                    var fileInfo = FileVersionInfo.GetVersionInfo(exePath);
                                    if (!string.IsNullOrEmpty(fileInfo.FileDescription))
                                        return fileInfo.FileDescription;
                                    return Path.GetFileNameWithoutExtension(exePath);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
            }

            return null;
        }

        /// <summary>
        /// 「開く」メニュー項目を作成します
        /// </summary>
        private static MenuItem? CreateOpenMenuItem(string[] filePaths, System.Windows.Media.Brush backgroundBrush, System.Windows.Media.Brush foregroundBrush, Window ownerWindow, Action? onMenuItemClicked, ContextMenu contextMenu)
        {
            try
            {
                if (filePaths == null || filePaths.Length == 0)
                    return null;

                // 最初のファイルの関連付け情報を使用
                var firstFilePath = filePaths[0];
                var programName = GetAssociatedProgramName(firstFilePath);
                var menuHeader = string.IsNullOrEmpty(programName) 
                    ? LocalizationHelper.GetString("Open", "開く") 
                    : $"{LocalizationHelper.GetString("Open", "開く")} ({programName})";

                var openMenuItem = new MenuItem
                {
                    Header = menuHeader,
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Document24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };

                openMenuItem.Click += (s, e) =>
                {
                    e.Handled = true;
                    onMenuItemClicked?.Invoke();
                    contextMenu.IsOpen = false;

                    try
                    {
                        // すべてのファイルを関連付けられたプログラムで開く
                        foreach (var filePath in filePaths)
                        {
                            if (File.Exists(filePath))
                            {
                                var processStartInfo = new ProcessStartInfo
                                {
                                    FileName = filePath,
                                    UseShellExecute = true,
                                    Verb = "open"
                                };
                                Process.Start(processStartInfo);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Application.Current.Dispatcher.InvokeAsync(async () =>
                        {
                            var messageBox = new Wpf.Ui.Controls.MessageBox
                            {
                                Title = LocalizationHelper.GetString("Error", "エラー"),
                                Content = LocalizationHelper.GetString("OpenFileError", "ファイルを開く際にエラーが発生しました。\n{0}", ex.Message),
                                CloseButtonText = "OK",
                                Owner = ownerWindow
                            };
                            await messageBox.ShowDialogAsync();
                        });
                    }
                };

                return openMenuItem;
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
                return null;
            }
        }

        /// <summary>
        /// ファイルの拡張子から関連付けられたプログラムのリストを取得します
        /// </summary>
        private static List<(string Name, string ExecutablePath)> GetAssociatedPrograms(string filePath)
        {
            var programs = new List<(string Name, string ExecutablePath)>();

            try
            {
                var extension = Path.GetExtension(filePath);
                if (string.IsNullOrEmpty(extension))
                    return programs;

                // レジストリから関連付け情報を取得
                // HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\<拡張子>\OpenWithList
                var openWithListKey = Registry.CurrentUser.OpenSubKey(
                    $@"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\{extension}\OpenWithList");
                if (openWithListKey != null)
                {
                    var mruList = openWithListKey.GetValue("MRUList") as string;
                    if (!string.IsNullOrEmpty(mruList))
                    {
                        foreach (var mruChar in mruList)
                        {
                            var programKey = openWithListKey.GetValue(mruChar.ToString()) as string;
                            if (!string.IsNullOrEmpty(programKey))
                            {
                                var programInfo = GetProgramInfo(programKey);
                                if (programInfo.HasValue && !programs.Any(p => p.ExecutablePath.Equals(programInfo.Value.ExecutablePath, StringComparison.OrdinalIgnoreCase)))
                                {
                                    programs.Add(programInfo.Value);
                                }
                            }
                        }
                    }
                    openWithListKey.Dispose();
                }

                // HKEY_CLASSES_ROOT\<拡張子>\OpenWithProgids からも取得
                using (var key = Registry.ClassesRoot.OpenSubKey(extension))
                {
                    if (key != null)
                    {
                        using (var openWithProgids = key.OpenSubKey("OpenWithProgids"))
                        {
                            if (openWithProgids != null)
                            {
                                foreach (var progIdName in openWithProgids.GetValueNames())
                                {
                                    using (var progIdKey = Registry.ClassesRoot.OpenSubKey(progIdName))
                                    {
                                        if (progIdKey != null)
                                        {
                                            using (var shellKey = progIdKey.OpenSubKey("shell\\open\\command"))
                                            {
                                                if (shellKey != null)
                                                {
                                                    var command = shellKey.GetValue(null) as string;
                                                    if (!string.IsNullOrEmpty(command))
                                                    {
                                                        var exePath = ExtractExecutablePath(command);
                                                        if (!string.IsNullOrEmpty(exePath) && File.Exists(exePath))
                                                        {
                                                            var programInfo = GetProgramInfoFromPath(exePath);
                                                            if (programInfo.HasValue && !programs.Any(p => p.ExecutablePath.Equals(programInfo.Value.ExecutablePath, StringComparison.OrdinalIgnoreCase)))
                                                            {
                                                                programs.Add(programInfo.Value);
                                                            }
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // デフォルトの関連付けも追加
                var defaultProgram = GetAssociatedProgramName(filePath);
                if (!string.IsNullOrEmpty(defaultProgram))
                {
                    using (var key = Registry.ClassesRoot.OpenSubKey(extension))
                    {
                        if (key != null)
                        {
                            var progId = key.GetValue(null) as string;
                            if (!string.IsNullOrEmpty(progId))
                            {
                                using (var progIdKey = Registry.ClassesRoot.OpenSubKey(progId))
                                {
                                    if (progIdKey != null)
                                    {
                                        using (var shellKey = progIdKey.OpenSubKey("shell\\open\\command"))
                                        {
                                            if (shellKey != null)
                                            {
                                                var command = shellKey.GetValue(null) as string;
                                                if (!string.IsNullOrEmpty(command))
                                                {
                                                    var exePath = ExtractExecutablePath(command);
                                                    if (!string.IsNullOrEmpty(exePath) && File.Exists(exePath))
                                                    {
                                                        var programInfo = GetProgramInfoFromPath(exePath);
                                                        if (programInfo.HasValue && !programs.Any(p => p.ExecutablePath.Equals(programInfo.Value.ExecutablePath, StringComparison.OrdinalIgnoreCase)))
                                                        {
                                                            programs.Insert(0, programInfo.Value); // デフォルトを最初に追加
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
            }

            return programs;
        }

        /// <summary>
        /// プログラムキーからプログラム情報を取得します
        /// </summary>
        private static (string Name, string ExecutablePath)? GetProgramInfo(string programKey)
        {
            try
            {
                // プログラムキーから実行ファイルパスを取得
                using (var key = Registry.ClassesRoot.OpenSubKey($@"Applications\{programKey}\shell\open\command"))
                {
                    if (key != null)
                    {
                        var command = key.GetValue(null) as string;
                        if (!string.IsNullOrEmpty(command))
                        {
                            var exePath = ExtractExecutablePath(command);
                            if (!string.IsNullOrEmpty(exePath) && File.Exists(exePath))
                            {
                                return GetProgramInfoFromPath(exePath);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
            }

            return null;
        }

        /// <summary>
        /// 実行ファイルパスからプログラム情報を取得します
        /// </summary>
        private static (string Name, string ExecutablePath)? GetProgramInfoFromPath(string exePath)
        {
            try
            {
                if (File.Exists(exePath))
                {
                    // まず、Windows Shell APIを使用してローカライズされた表示名を取得を試みる
                    string? localizedName = GetLocalizedDisplayName(exePath);
                    
                    if (!string.IsNullOrEmpty(localizedName))
                    {
                        return (localizedName, exePath);
                    }

                    // Shell APIで取得できない場合は、FileVersionInfoから取得
                    var fileInfo = FileVersionInfo.GetVersionInfo(exePath);
                    var name = !string.IsNullOrEmpty(fileInfo.FileDescription) 
                        ? fileInfo.FileDescription 
                        : Path.GetFileNameWithoutExtension(exePath);
                    return (name, exePath);
                }
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
            }

            return null;
        }

        /// <summary>
        /// Windows Shell APIを使用してローカライズされた表示名を取得します
        /// </summary>
        private static string? GetLocalizedDisplayName(string filePath)
        {
            try
            {
                // IShellItemインターフェースを使用してローカライズされた表示名を取得
                var result = SHCreateItemFromParsingName(filePath, IntPtr.Zero, typeof(IShellItem).GUID, out var shellItem);
                if (result == 0 && shellItem != null)
                {
                    var hr = shellItem.GetDisplayName(SIGDN.NORMALDISPLAY, out var ppszName);
                    if (hr == 0 && ppszName != IntPtr.Zero)
                    {
                        try
                        {
                            var displayName = Marshal.PtrToStringUni(ppszName);
                            Marshal.FreeCoTaskMem(ppszName);
                            
                            if (!string.IsNullOrEmpty(displayName) && displayName != filePath)
                            {
                                // 表示名が取得できた場合、ファイル名のみを返す（パス全体ではなく）
                                // ただし、表示名がパス全体の場合は、ファイル名部分のみを返す
                                if (displayName.Contains("\\"))
                                {
                                    return Path.GetFileName(displayName);
                                }
                                return displayName;
                            }
                        }
                        catch
                        {
                            // メモリ解放に失敗した場合は無視
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
            }

            return null;
        }

        // IShellItemインターフェースの定義
        [ComImport]
        [Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItem
        {
            [PreserveSig]
            int BindToHandler(IntPtr pbc, [MarshalAs(UnmanagedType.LPStruct)] Guid bhid, [MarshalAs(UnmanagedType.LPStruct)] Guid riid, out IntPtr ppv);
            [PreserveSig]
            int GetParent(out IShellItem ppsi);
            [PreserveSig]
            int GetDisplayName(SIGDN sigdnName, out IntPtr ppszName);
            [PreserveSig]
            int GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
            [PreserveSig]
            int Compare(IShellItem psi, uint hint, out int piOrder);
        }

        private enum SIGDN : uint
        {
            NORMALDISPLAY = 0x00000000,
            PARENTRELATIVEPARSING = 0x80018001,
            PARENTRELATIVEFORADDRESSBAR = 0x8001c001,
            DESKTOPABSOLUTEPARSING = 0x80028000,
            PARENTRELATIVEEDITING = 0x80031001,
            DESKTOPABSOLUTEEDITING = 0x8004c001,
            FILESYSPATH = 0x80058000,
            URL = 0x80068000
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern int SHCreateItemFromParsingName(
            [MarshalAs(UnmanagedType.LPWStr)] string pszPath,
            IntPtr pbc,
            [MarshalAs(UnmanagedType.LPStruct)] Guid riid,
            [MarshalAs(UnmanagedType.Interface, IidParameterIndex = 2)] out IShellItem ppv);

        /// <summary>
        /// コマンドライン文字列から実行ファイルパスを抽出します
        /// </summary>
        private static string? ExtractExecutablePath(string command)
        {
            if (string.IsNullOrEmpty(command))
                return null;

            // ダブルクォートで囲まれている場合
            if (command.StartsWith("\"") && command.Contains("\""))
            {
                var endIndex = command.IndexOf('"', 1);
                if (endIndex > 0)
                {
                    return command.Substring(1, endIndex - 1);
                }
            }

            // スペースで区切られた最初の部分を取得
            var parts = command.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length > 0)
            {
                return parts[0].Trim('"');
            }

            return null;
        }

        /// <summary>
        /// 「プログラムを指定して開く」メニュー項目を作成します
        /// </summary>
        private static MenuItem? CreateOpenWithMenuItem(string[] filePaths, System.Windows.Media.Brush backgroundBrush, System.Windows.Media.Brush borderBrush, System.Windows.Media.Brush foregroundBrush, Window ownerWindow, Action? onMenuItemClicked, ContextMenu contextMenu)
        {
            try
            {
                if (filePaths == null || filePaths.Length == 0)
                    return null;

                // 最初のファイルの関連付け情報を使用
                var firstFilePath = filePaths[0];
                var programs = GetAssociatedPrograms(firstFilePath);

                if (programs.Count == 0)
                    return null; // プログラムが見つからない場合はメニューを表示しない

                var openWithMenuItem = new MenuItem
                {
                    Header = LocalizationHelper.GetString("OpenWith", "プログラムを指定して開く"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.Document24 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };

                // サブメニューのスタイルを設定
                openWithMenuItem.SubmenuOpened += (s, e) =>
                {
                    Application.Current.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                    {
                        ApplySubmenuStyle(openWithMenuItem, backgroundBrush, borderBrush, foregroundBrush);
                    }));
                };

                // 各プログラムをサブメニュー項目として追加
                foreach (var (programName, executablePath) in programs)
                {
                    var programMenuItem = new MenuItem
                    {
                        Header = programName,
                        Padding = new Thickness(8, 6, 8, 6),
                        MinHeight = 32,
                        Background = backgroundBrush,
                        Foreground = foregroundBrush,
                        Tag = executablePath // 実行ファイルパスを保存
                    };

                    programMenuItem.Click += (s, e) =>
                    {
                        e.Handled = true;
                        onMenuItemClicked?.Invoke();
                        contextMenu.IsOpen = false;

                        try
                        {
                            var exePath = (s as MenuItem)?.Tag as string;
                            if (!string.IsNullOrEmpty(exePath))
                            {
                                // すべてのファイルを指定されたプログラムで開く
                                foreach (var filePath in filePaths)
                                {
                                    if (File.Exists(filePath))
                                    {
                                        var processStartInfo = new ProcessStartInfo
                                        {
                                            FileName = exePath,
                                            Arguments = $"\"{filePath}\"",
                                            UseShellExecute = false
                                        };
                                        Process.Start(processStartInfo);
                                    }
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            _ = ex; // ログ出力は不要
                            Application.Current!.Dispatcher.InvokeAsync(async () =>
                            {
                                var messageBox = new Wpf.Ui.Controls.MessageBox
                                {
                                    Title = LocalizationHelper.GetString("Error", "エラー"),
                                    Content = LocalizationHelper.GetString("OpenWithProgramError", "プログラムでファイルを開く際にエラーが発生しました。\n{0}", ex.Message),
                                    CloseButtonText = "OK",
                                    Owner = ownerWindow
                                };
                                await messageBox.ShowDialogAsync();
                            });
                        }
                    };

                    openWithMenuItem.Items.Add(programMenuItem);
                }

                return openWithMenuItem;
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
                return null;
            }
        }

        /// <summary>
        /// 「ターミナルで開く」メニュー項目を作成します
        /// </summary>
        private static MenuItem? CreateOpenTerminalMenuItem(string directoryPath, System.Windows.Media.Brush backgroundBrush, System.Windows.Media.Brush foregroundBrush, Window ownerWindow, Action? onMenuItemClicked, ContextMenu contextMenu)
        {
            try
            {
                if (string.IsNullOrEmpty(directoryPath) || !Directory.Exists(directoryPath))
                    return null;

                var openTerminalMenuItem = new MenuItem
                {
                    Header = LocalizationHelper.GetString("OpenTerminal", "ターミナルで開く"),
                    Icon = new SymbolIcon { Symbol = SymbolRegular.WindowConsole20 },
                    Padding = new Thickness(8, 6, 8, 6),
                    MinHeight = 32,
                    Background = backgroundBrush,
                    Foreground = foregroundBrush
                };

                openTerminalMenuItem.Click += (s, e) =>
                {
                    e.Handled = true;
                    onMenuItemClicked?.Invoke();
                    contextMenu.IsOpen = false;

                    try
                    {
                        // PowerShellを優先的に使用
                        var powershellPath = FastExplorer.Helpers.PowerShellPathHelper.GetPowerShellPath();
                        if (!string.IsNullOrEmpty(powershellPath))
                        {
                            var processStartInfo = new ProcessStartInfo
                            {
                                FileName = powershellPath,
                                WorkingDirectory = directoryPath,
                                UseShellExecute = true
                            };
                            Process.Start(processStartInfo);
                        }
                        else
                        {
                            // PowerShellが見つからない場合はコマンドプロンプトを使用
                            var cmdPath = Environment.GetEnvironmentVariable("COMSPEC") ?? "cmd.exe";
                            var processStartInfo = new ProcessStartInfo
                            {
                                FileName = cmdPath,
                                Arguments = $"/K cd /d \"{directoryPath}\"",
                                WorkingDirectory = directoryPath,
                                UseShellExecute = true
                            };
                            Process.Start(processStartInfo);
                        }
                    }
                    catch (Exception ex)
                    {
                        _ = ex; // ログ出力は不要
                        Application.Current.Dispatcher.InvokeAsync(async () =>
                        {
                            var messageBox = new Wpf.Ui.Controls.MessageBox
                            {
                                Title = LocalizationHelper.GetString("Error", "エラー"),
                                Content = LocalizationHelper.GetString("OpenTerminalError", "ターミナルを開く際にエラーが発生しました。\n{0}", ex.Message),
                                CloseButtonText = "OK",
                                Owner = ownerWindow
                            };
                            await messageBox.ShowDialogAsync();
                        });
                    }
                };

                return openTerminalMenuItem;
            }
            catch (Exception ex)
            {
                _ = ex; // ログ出力は不要
                return null;
            }
        }

        /// <summary>
        /// ディレクトリ内のすべてのファイルをアーカイブに追加します（再帰的）
        /// </summary>
        private static void AddDirectoryToArchive(ZipArchive archive, string directoryPath, string archivePathPrefix)
        {
            // ファイルがなくても、フォルダー自体を記録する。
            archive.CreateEntry(archivePathPrefix.Replace('\\', '/').TrimEnd('/') + "/");
            // ディレクトリ内のファイルを追加
            foreach (var file in Directory.GetFiles(directoryPath))
            {
                var relativePath = Path.Combine(archivePathPrefix, Path.GetFileName(file)).Replace('\\', '/');
                using var source = File.OpenRead(file);
                using var entry = archive.CreateEntry(relativePath, CompressionLevel.Optimal).Open();
                source.CopyTo(entry);
            }

            // サブディレクトリを再帰的に処理
            foreach (var subDir in Directory.GetDirectories(directoryPath))
            {
                var subDirName = Path.GetFileName(subDir);
                var subDirArchivePath = Path.Combine(archivePathPrefix, subDirName).Replace('\\', '/');
                AddDirectoryToArchive(archive, subDir, subDirArchivePath);
            }
        }

        /// <summary>
        /// 現在表示中の背景メニューを取得します（メッセージフック用）
        /// </summary>
        internal static FilesContextMenu? GetCurrentBackgroundMenu()
        {
            lock (_lockObject)
            {
                return _currentBackgroundMenu;
            }
        }
    }
}


