// Copyright (c) Files Community
// Licensed under the MIT License.

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using SharpCompress.Archives;
using SharpCompress.Archives.Zip;
using SharpCompress.Common;
using SharpCompress.Writers;
using SharpCompress.Writers.Zip;
using Wpf.Ui.Controls;
using MenuItem = Wpf.Ui.Controls.MenuItem;
using TextBlock = System.Windows.Controls.TextBlock;
using FastExplorer;
using FastExplorer.Helpers;
using FastExplorer.Services;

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
        private static ContextMenu? _currentContextMenu = null; // 現在表示中のメニューを保持
        private static FilesContextMenu? _currentBackgroundMenu = null; // 背景メニュー用の現在のメニュー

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
                            System.Diagnostics.Debug.WriteLine($"MenuInvocationTracker: Timeout waiting for task completion");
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
                            System.Diagnostics.Debug.WriteLine($"MenuInvocationTracker: Task was canceled");
                        }
                        catch (ObjectDisposedException)
                        {
                            // オブジェクトが破棄された場合は無視
                            System.Diagnostics.Debug.WriteLine($"MenuInvocationTracker: Object was disposed");
                        }
                        catch (Exception ex)
                        {
                            // その他の例外も無視（ログは既に出力されているはず）
                            System.Diagnostics.Debug.WriteLine($"MenuInvocationTracker: Task exception: {ex.GetType().Name} - {ex.Message}");
                        }
                    }
                }
                catch (OperationCanceledException)
                {
                    // タイムアウトまたはキャンセルされた場合は無視
                    System.Diagnostics.Debug.WriteLine($"MenuInvocationTracker: WaitForCompletionAsync was canceled");
                }
                catch (ObjectDisposedException)
                {
                    // オブジェクトが破棄された場合は無視
                    System.Diagnostics.Debug.WriteLine($"MenuInvocationTracker: WaitForCompletionAsync - Object was disposed");
                }
                catch (Exception ex)
                {
                    // その他の例外も無視
                    System.Diagnostics.Debug.WriteLine($"MenuInvocationTracker: WaitForCompletionAsync exception: {ex.GetType().Name} - {ex.Message}");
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
        public static void ShowContextMenu(string[] filePaths, Window ownerWindow, int x, int y, Action? onClosed = null, System.Windows.FrameworkElement? placementTarget = null, Action? onMenuItemClicked = null)
        {
            if (filePaths == null || filePaths.Length == 0)
                return;

            if (ownerWindow == null)
                return;

            // 設定を取得して、どちらのメニューを表示するか判定
            var contextMenuType = GetContextMenuType();
            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: contextMenuType = {contextMenuType}");

            if (contextMenuType == ContextMenuType.OSStandard)
            {
                // OS標準のメニューを表示
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Using OS standard context menu");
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
                // タイマーでリフレッシュ（メニュー項目がクリックされた場合はonMenuItemClickedで既にリフレッシュされている）
                if (onClosed != null)
                {
                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Setting up timer for OS standard menu refresh");
                    var timer = new System.Windows.Threading.DispatcherTimer
                    {
                        Interval = TimeSpan.FromMilliseconds(1500) // コマンド実行の完了を待つ
                    };
                    timer.Tick += (s, e) =>
                    {
                        System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Timer ticked, calling onClosed");
                        timer.Stop();
                        onClosed();
                    };
                    timer.Start();
                }
                return;
            }
            else if (contextMenuType == ContextMenuType.Custom)
            {
                // 独自右クリックメニューを表示（カスタムメニュー項目）
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Using custom context menu");
                ShowCustomContextMenu(filePaths, ownerWindow, x, y, onClosed, placementTarget, onMenuItemClicked);
                return;
            }

            // テーマカラー適用のメニューを表示（WindowsシェルメニューをWPFでラップ）
            // 既にメニューを表示中の場合は、前のメニューを閉じて新しいメニューを表示する
            lock (_lockObject)
            {
                if (_isShowingMenu && _currentContextMenu != null)
                {
                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Closing previous menu to show new one");
                    // UIスレッドで前のメニューを閉じる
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
                                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Previous menu closed");
                                }
                            }, System.Windows.Threading.DispatcherPriority.Normal);
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        // 操作がキャンセルされた場合は無視
                        System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Dispatcher.Invoke was canceled when closing previous menu");
                    }
                    catch (InvalidOperationException)
                    {
                        // Dispatcherが無効な場合は無視
                        System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Dispatcher is invalid when closing previous menu");
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error closing previous menu: {ex.GetType().Name} - {ex.Message}");
                    }
                }
                _isShowingMenu = true;
                _currentContextMenu = null; // 新しいメニューを表示する前にクリア
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: _isShowingMenu set to true");
            }

            // UIスレッドで非同期処理を実行
            _ = ShowContextMenuAsync(filePaths, ownerWindow, x, y, onClosed, placementTarget);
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
            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: ShowBackgroundContextMenu: contextMenuType = {contextMenuType}");

            if (contextMenuType == ContextMenuType.OSStandard)
            {
                // OS標準のメニューを表示（テーマカラーを適用しない）
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Using OS standard background context menu");
                _ = ShowBackgroundContextMenuNativeAsync(folderPath, ownerWindow, x, y, onClosed, onMenuItemClicked);
                return;
            }
            else if (contextMenuType == ContextMenuType.Custom)
            {
                // 独自右クリックメニューはShowFolderContextMenuで処理されるため、ここでは処理しない
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Custom context menu type, should be handled by ShowFolderContextMenu");
                return;
            }

            // テーマカラー適用のメニューを表示
            _ = ShowBackgroundContextMenuAsync(folderPath, ownerWindow, x, y, onClosed, placementTarget, onMenuItemClicked);
        }

        private static async Task ShowBackgroundContextMenuNativeAsync(string folderPath, Window ownerWindow, int x, int y, Action? onClosed = null, Action? onMenuItemClicked = null)
        {
            FilesContextMenu? contextMenu = null;
            try
            {
                // Get background context menu from Files implementation
                var hwnd = new System.Windows.Interop.WindowInteropHelper(ownerWindow).Handle;
                contextMenu = await FilesContextMenu.GetContextMenuForFolderBackground(
                    folderPath,
                    hwnd,
                    flags: (uint)(Vanara.PInvoke.Shell32.CMF.CMF_EXPLORE));

                if (contextMenu == null)
                {
                    lock (_lockObject)
                    {
                        _isShowingMenu = false;
                    }
                    onClosed?.Invoke();
                    return;
                }

                // メッセージフック用に_currentBackgroundMenuを設定
                lock (_lockObject)
                {
                    _currentBackgroundMenu = contextMenu;
                }

                try
                {
                    // OS標準のメニューを表示（ShowNativeMenuを使用）
                    System.Diagnostics.Debug.WriteLine($"ShowBackgroundContextMenuNativeAsync: Calling ShowNativeMenu with hwnd={hwnd}, x={x}, y={y}");
                    System.Diagnostics.Debug.WriteLine($"TPM ownerHwnd=0x{hwnd.ToInt64():X}");
                    var selected = await contextMenu.ShowNativeMenu(hwnd, x, y);
                    System.Diagnostics.Debug.WriteLine($"ShowBackgroundContextMenuNativeAsync: ShowNativeMenu returned {selected}");
                    
                    if (selected != 0)
                    {
                        // メニュー項目がクリックされた
                        onMenuItemClicked?.Invoke();
                    }
                }
                finally
                {
                    // メニュー表示終了後に_currentBackgroundMenuをクリア
                    lock (_lockObject)
                    {
                        _currentBackgroundMenu = null;
                    }
                }

                // OS標準メニューの場合は、TrackPopupMenuExが返った時点でメニューが閉じられているため、
                // タイマーでリフレッシュ（メニュー項目がクリックされた場合はonMenuItemClickedで既にリフレッシュされている）
                if (onClosed != null)
                {
                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Setting up timer for OS standard background menu refresh");
                    var timer = new System.Windows.Threading.DispatcherTimer
                    {
                        Interval = TimeSpan.FromMilliseconds(1500) // コマンド実行の完了を待つ
                    };
                    timer.Tick += (s, e) =>
                    {
                        System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Timer ticked, calling onClosed for background menu");
                        timer.Stop();
                        onClosed();
                    };
                    timer.Start();
                }
            }
            catch (OperationCanceledException)
            {
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Background context menu operation was canceled");
                lock (_lockObject)
                {
                    _isShowingMenu = false;
                }
                onClosed?.Invoke();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error showing background context menu: {ex.GetType().Name} - {ex.Message}");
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
                    catch (OperationCanceledException)
                    {
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispose was canceled for background context menu");
                    }
                    catch (ObjectDisposedException)
                    {
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background context menu was already disposed");
                    }
                    catch (Exception disposeEx)
                    {
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error disposing background context menu: {disposeEx.GetType().Name} - {disposeEx.Message}");
                    }
                }
                onClosed?.Invoke();
            }
            finally
            {
                contextMenu?.Dispose();
            }
        }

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
                ContextMenu? wpfContextMenu = null;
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
                    wpfContextMenu = new ContextMenu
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
                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background context menu closed. Time since open: {timeSinceOpen.TotalMilliseconds}ms");

                            if (timeSinceOpen.TotalMilliseconds < 300 && wpfContextMenu.StaysOpen)
                            {
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background menu closed too quickly, reopening...");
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
                                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background menu reopened");
                                            }
                                        }), System.Windows.Threading.DispatcherPriority.Normal);
                                    }
                                }
                                catch (OperationCanceledException)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher.BeginInvoke was canceled when reopening background menu");
                                }
                                catch (InvalidOperationException)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher is invalid when reopening background menu");
                                }
                                catch (Exception ex)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error reopening background menu: {ex.GetType().Name} - {ex.Message}");
                                }
                                return;
                            }

                            lock (_lockObject)
                            {
                                _isShowingMenu = false;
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
                                    await tracker.WaitForCompletionAsync(TimeSpan.FromSeconds(2)).ConfigureAwait(false);
                                }
                                catch (OperationCanceledException)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: WaitForCompletionAsync was canceled for background menu");
                                }
                                catch (Exception ex)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error waiting for task completion in background menu: {ex.GetType().Name} - {ex.Message}");
                                }

                                try
                                {
                                    cm.Dispose();
                                }
                                catch (OperationCanceledException)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispose was canceled for background menu");
                                }
                                catch (ObjectDisposedException)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background context menu was already disposed");
                                }
                                catch (Exception ex)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error disposing background context menu: {ex.GetType().Name} - {ex.Message}");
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
                                    catch (OperationCanceledException)
                                    {
                                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher.Invoke was canceled for background menu");
                                    }
                                    catch (InvalidOperationException)
                                    {
                                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher is invalid for background menu");
                                    }
                                    catch (Exception ex)
                                    {
                                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error clearing background menu tag: {ex.GetType().Name} - {ex.Message}");
                                    }
                                }
                            }

                            try
                            {
                                onClosed?.Invoke();
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error in onClosed callback for background menu: {ex.GetType().Name} - {ex.Message}");
                            }
                        }
                        catch (OperationCanceledException)
                        {
                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background context menu closed event handler was canceled");
                        }
                        catch (ObjectDisposedException)
                        {
                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background context menu closed event handler - Object was disposed");
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Unexpected error in background context menu closed event handler: {ex.GetType().Name} - {ex.Message}");
                        }
                        finally
                        {
                            try
                            {
                                onClosed?.Invoke();
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error in finally block onClosed callback for background menu: {ex.GetType().Name} - {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Background context menu operation was canceled");
                lock (_lockObject)
                {
                    _isShowingMenu = false;
                }
                onClosed?.Invoke();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error showing background context menu: {ex.GetType().Name} - {ex.Message}");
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
                    catch (OperationCanceledException)
                    {
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispose was canceled for background context menu");
                    }
                    catch (ObjectDisposedException)
                    {
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Background context menu was already disposed");
                    }
                    catch (Exception disposeEx)
                    {
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error disposing background context menu: {disposeEx.GetType().Name} - {disposeEx.Message}");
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
                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Using cached ContextMenuType = {_cachedContextMenuType.Value} ({(int)_cachedContextMenuType.Value})");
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
                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Application.Current is App, getting WindowSettingsService");
                    var windowSettingsService = App.Services?.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                    if (windowSettingsService != null)
                    {
                        var settings = windowSettingsService.GetSettings();
                        result = settings.ContextMenuType;
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: ContextMenuType value = {result} ({(int)result}) from settings");
                    }
                    else
                    {
                        System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: WindowSettingsService is null, trying to read from file directly");
                        // WindowSettingsServiceが利用できない場合は、設定ファイルから直接読み込む
                        result = GetContextMenuTypeFromFile();
                    }
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Application.Current is not App (type: {Application.Current?.GetType().FullName ?? "null"}), trying to read from file directly");
                    // Application.CurrentがAppでない場合も、設定ファイルから直接読み込む
                    result = GetContextMenuTypeFromFile();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error getting ContextMenuType setting: {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Stack trace: {ex.StackTrace}");
                // エラーが発生した場合は、設定ファイルから直接読み込む
                try
                {
                    result = GetContextMenuTypeFromFile();
                }
                catch
                {
                    // それでもエラーが発生した場合は、デフォルト値を使用
                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Failed to read from file, using default OSStandard");
                }
            }

            // キャッシュに保存
            lock (_cacheLock)
            {
                _cachedContextMenuType = result;
                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Cached ContextMenuType = {result} ({(int)result})");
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
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: ContextMenuType value = {settings.ContextMenuType} ({(int)settings.ContextMenuType}) from file");
                        return settings.ContextMenuType;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error reading ContextMenuType from file: {ex.Message}");
            }

            // デフォルト値
            System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Using default OSStandard (file read failed)");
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
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: ContextMenuType cache invalidated");
            }
        }

        /// <summary>
        /// 独自右クリックメニューを表示します（カスタムメニュー項目）
        /// </summary>
        private static void ShowCustomContextMenu(string[] filePaths, Window ownerWindow, int x, int y, Action? onClosed = null, System.Windows.FrameworkElement? placementTarget = null, Action? onMenuItemClicked = null)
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
            var wpfContextMenu = new ContextMenu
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
            // メニューの順序：開く、新規作成、圧縮、プロパティ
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
                            System.Diagnostics.Debug.WriteLine($"ShowCustomContextMenu: Error creating folder: {ex.Message}");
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
                            System.Diagnostics.Debug.WriteLine($"ShowCustomContextMenu: Error creating text file: {ex.Message}");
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
                            ExtractZipFile(firstPath, Path.GetDirectoryName(firstPath) ?? string.Empty);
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
                            System.Diagnostics.Debug.WriteLine($"ShowCustomContextMenu: Error extracting zip file: {ex.Message}");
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
                            System.Diagnostics.Debug.WriteLine($"ShowCustomContextMenu: Error compressing files: {ex.Message}");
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

            // セパレーターを追加（圧縮メニューとプロパティメニューの間）
            if (wpfContextMenu.Items.Count > 0)
            {
                wpfContextMenu.Items.Add(new System.Windows.Controls.Separator());
            }

            // プロパティメニュー項目
            var propertiesMenuItem = new MenuItem
            {
                Header = LocalizationHelper.GetString("Properties", "プロパティ"),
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
                    System.Diagnostics.Debug.WriteLine($"ShowCustomContextMenu: Error opening properties dialog: {ex.Message}");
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
                    System.Diagnostics.Debug.WriteLine($"ShowCustomContextMenu: Error in Closed event: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"ShowCustomContextMenu: Using MousePoint placement at screen ({x}, {y}), PlacementTarget: {targetElement.GetType().Name}");

                if (ownerWindow != null)
                {
                    ownerWindow.Activate();
                    ownerWindow.Focus();
                }

                wpfContextMenu.IsOpen = true;
            }, System.Windows.Threading.DispatcherPriority.Normal);
        }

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
                ContextMenu? wpfContextMenu = null;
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
                    wpfContextMenu = new ContextMenu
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
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Context menu closed. Reason: {e.Source}, IsOpen: {wpfContextMenu.IsOpen}, Time since open: {timeSinceOpen.TotalMilliseconds}ms");

                        // メニューが開いてから300ms以内に閉じた場合は、再オープンする
                        if (timeSinceOpen.TotalMilliseconds < 300 && wpfContextMenu.StaysOpen)
                        {
                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Menu closed too quickly, reopening...");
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
                                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Menu reopened");
                                        }
                                    }), System.Windows.Threading.DispatcherPriority.Normal);
                                }
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作がキャンセルされた場合は無視
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher.BeginInvoke was canceled when reopening menu");
                            }
                            catch (InvalidOperationException)
                            {
                                // Dispatcherが無効な場合は無視
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher is invalid when reopening menu");
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error reopening menu: {ex.GetType().Name} - {ex.Message}");
                            }
                            return; // 再オープンする場合は、ここで処理を終了
                        }

                        // メニューが閉じる原因をデバッグするため、スタックトレースを出力（デバッグビルド時のみ）
#if DEBUG
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Stack trace: {Environment.StackTrace}");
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
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: WaitForCompletionAsync was canceled");
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error waiting for task completion: {ex.GetType().Name} - {ex.Message}");
                            }

                            try
                            {
                                // タスク完了後に破棄
                                cm.Dispose();
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作がキャンセルされた場合は無視
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispose was canceled");
                            }
                            catch (ObjectDisposedException)
                            {
                                // 既に破棄されている場合は無視
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: ContextMenu was already disposed");
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error disposing context menu: {ex.GetType().Name} - {ex.Message}");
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
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher.Invoke was canceled");
                                }
                                catch (InvalidOperationException)
                                {
                                    // Dispatcherが無効な場合は無視
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Dispatcher is invalid");
                                }
                                catch (Exception ex)
                                {
                                    System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error clearing menu tag: {ex.GetType().Name} - {ex.Message}");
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
                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error in onClosed callback: {ex.GetType().Name} - {ex.Message}");
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        // 操作がキャンセルされた場合は無視（メニューが閉じられたため）
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Closed event handler was canceled");
                    }
                    catch (ObjectDisposedException)
                    {
                        // オブジェクトが破棄された場合は無視
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Closed event handler - Object was disposed");
                    }
                    catch (Exception ex)
                    {
                        // その他の例外も無視してアプリケーションをクラッシュさせない
                        System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Unexpected error in Closed event handler: {ex.GetType().Name} - {ex.Message}");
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
                            System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error in onClosed callback (finally): {ex.GetType().Name} - {ex.Message}");
                        }
                    }
                };

                // メニューが開かれたことを確認（エラー時のフラグリセット用）
                wpfContextMenu.Opened += (s, e) =>
                {
                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Context menu opened");
                    // メニューが開いた直後に閉じるのを防ぐため、StaysOpenをtrueに設定（既にtrueに設定済み）
                    System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: StaysOpen is already true to prevent immediate closing");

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
                                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Menu closed by outside left click, event handled to prevent ListView refresh");
                            }
                            else
                            {
                                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Menu closed by outside click");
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
                            System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: PreviewMouseDown handler removed on menu close");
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
                System.Diagnostics.Debug.WriteLine("FilesContextMenuWrapper: Operation was canceled");
                lock (_lockObject)
                {
                    _isShowingMenu = false;
                }
                onClosed?.Invoke();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"FilesContextMenuWrapper: Error showing context menu: {ex}");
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
                                        System.Diagnostics.Debug.WriteLine($"Error setting icon on UI thread: {ex}");
                                    }
                                }));
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine($"Error loading icon asynchronously: {ex}");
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
                                System.Diagnostics.Debug.WriteLine("MenuItem Click: ContextMenu was disposed");
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作がキャンセルされた場合は無視
                                System.Diagnostics.Debug.WriteLine("MenuItem Click: Operation was canceled");
                            }
                            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
                            {
                                // COM例外やアクセス権限例外は無視
                                System.Diagnostics.Debug.WriteLine($"MenuItem Click: COM/Access exception: {ex}");
                            }
                            catch (Exception ex)
                            {
                                // その他の予期しない例外も無視してアプリケーションをクラッシュさせない
                                System.Diagnostics.Debug.WriteLine($"MenuItem Click: Error invoking menu item: {ex}");
                            }
                        };
                    }

                    items.Add(wpfMenuItem);
                }
            }
        }

        private static async Task LoadSubMenuAsync(MenuItem parentMenuItem, FilesContextMenu contextMenu, List<Win32ContextMenuItem> subItems, System.Windows.Media.Brush? foregroundBrush = null, MenuInvocationTracker? invocationTracker = null, Action? onMenuItemClicked = null)
        {
            try
            {
                // Load submenu if needed
                var loadResult = await contextMenu.LoadSubMenu(subItems);
                if (!loadResult)
                {
                    System.Diagnostics.Debug.WriteLine("LoadSubMenuAsync: Failed to load submenu");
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
                                            System.Diagnostics.Debug.WriteLine($"Error setting submenu icon on UI thread: {ex}");
                                        }
                                    }));
                                }
                                catch (Exception ex)
                                {
                                    System.Diagnostics.Debug.WriteLine($"Error loading submenu icon asynchronously: {ex}");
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
                                    System.Diagnostics.Debug.WriteLine("SubMenuItem Click: ContextMenu was disposed");
                                }
                                catch (OperationCanceledException)
                                {
                                    // 操作がキャンセルされた場合は無視
                                    System.Diagnostics.Debug.WriteLine("SubMenuItem Click: Operation was canceled");
                                }
                                catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
                                {
                                    // COM例外やアクセス権限例外は無視
                                    System.Diagnostics.Debug.WriteLine($"SubMenuItem Click: COM/Access exception: {ex}");
                                }
                                catch (Exception ex)
                                {
                                    // その他の予期しない例外も無視してアプリケーションをクラッシュさせない
                                    System.Diagnostics.Debug.WriteLine($"SubMenuItem Click: Error invoking submenu item: {ex}");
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
                System.Diagnostics.Debug.WriteLine("LoadSubMenuAsync: Operation was canceled");
            }
            catch (ObjectDisposedException)
            {
                // contextMenuが既に破棄されている場合は無視
                System.Diagnostics.Debug.WriteLine("LoadSubMenuAsync: ContextMenu was disposed");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"LoadSubMenuAsync: Error loading submenu: {ex}");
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
                System.Diagnostics.Debug.WriteLine("InvokeShellMenuItemAsync: menuItem or contextMenu is null");
                return;
            }

            try
            {
                var menuId = menuItem.ID;
                if (menuId < 0)
                {
                    System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: Invalid menu ID: {menuId}");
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
                        System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: Operation timed out after 30 seconds (verb: {verb})");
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
                    System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: Operation was canceled (verb: {verb})");
                    return;
                }
            }
            catch (ObjectDisposedException ex)
            {
                // contextMenuが既に破棄されている場合は無視
                System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: ContextMenu was disposed: {ex.Message}");
            }
            catch (OperationCanceledException ex)
            {
                // 操作がキャンセルされた場合は無視（contextMenuが破棄された場合など）
                System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: Operation was canceled: {ex.Message}");
            }
            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
            {
                // COM例外やアクセス権限例外は無視
                System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: COM/Access exception: {ex.GetType().Name} - {ex.Message}");
            }
            catch (Exception ex)
            {
                // その他の予期しない例外も無視してアプリケーションをクラッシュさせない
                System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: Error invoking menu item ({menuItem.Label}): {ex.GetType().Name} - {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"InvokeShellMenuItemAsync: Stack trace: {ex.StackTrace}");
            }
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

        /// <summary>
        /// ZIPファイルを展開します
        /// </summary>
        private static void ExtractZipFile(string zipPath, string extractToPath)
        {
            using (var archive = SharpCompress.Archives.Zip.ZipArchive.Open(zipPath))
            {
                foreach (var entry in archive.Entries.Where(e => !e.IsDirectory))
                {
                    if (entry.Key is null)
                    {
                        continue;
                    }
                    var destinationPath = Path.Combine(extractToPath, entry.Key);
                    var destinationDir = Path.GetDirectoryName(destinationPath);
                    if (!string.IsNullOrEmpty(destinationDir) && !Directory.Exists(destinationDir))
                    {
                        Directory.CreateDirectory(destinationDir);
                    }

                    using (var entryStream = entry.OpenEntryStream())
                    using (var fileStream = new FileStream(destinationPath, FileMode.Create, FileAccess.Write))
                    {
                        entryStream.CopyTo(fileStream);
                    }
                }
            }
        }

        /// <summary>
        /// ファイルまたはフォルダーをZIPファイルに圧縮します
        /// </summary>
        private static void CompressToZip(string[] paths, string zipPath)
        {
            using (var fileStream = new FileStream(zipPath, FileMode.Create, FileAccess.Write))
            using (var writer = new ZipWriter(fileStream, new ZipWriterOptions(CompressionType.Deflate)))
            {
                foreach (var path in paths)
                {
                    if (File.Exists(path))
                    {
                        // ファイルを追加
                        using (var entryStream = File.OpenRead(path))
                        {
                            writer.Write(Path.GetFileName(path), entryStream);
                        }
                    }
                    else if (Directory.Exists(path))
                    {
                        // フォルダー内のすべてのファイルを追加
                        var dirName = Path.GetFileName(path);
                        if (string.IsNullOrEmpty(dirName))
                            dirName = Path.GetDirectoryName(path);

                        if (dirName is not null)
                        {
                            AddDirectoryToArchive(writer, path, dirName);
                        }
                    }
                }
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
                System.Diagnostics.Debug.WriteLine($"GetAssociatedProgramName: Error getting program name: {ex.Message}");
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
                        System.Diagnostics.Debug.WriteLine($"CreateOpenMenuItem: Error opening file: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"CreateOpenMenuItem: Error creating open menu item: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"GetAssociatedPrograms: Error getting programs: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"GetProgramInfo: Error getting program info: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"GetProgramInfoFromPath: Error getting program info from path: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"GetLocalizedDisplayName: Error getting localized display name: {ex.Message}");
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
                            System.Diagnostics.Debug.WriteLine($"CreateOpenWithMenuItem: Error opening file with program: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"CreateOpenWithMenuItem: Error creating open with menu item: {ex.Message}");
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
                        var powershellPath = GetPowerShellPath();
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
                        System.Diagnostics.Debug.WriteLine($"CreateOpenTerminalMenuItem: Error opening terminal: {ex.Message}");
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
                System.Diagnostics.Debug.WriteLine($"CreateOpenTerminalMenuItem: Error creating open terminal menu item: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// PowerShellのパスを取得します
        /// </summary>
        private static string? GetPowerShellPath()
        {
            try
            {
                // PowerShell 7 (pwsh.exe) を優先的に探す
                var programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
                var programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
                var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

                // PowerShell 7の一般的なパス
                var possiblePaths = new[]
                {
                    Path.Combine(programFiles, "PowerShell", "7", "pwsh.exe"),
                    Path.Combine(programFilesX86, "PowerShell", "7", "pwsh.exe"),
                    Path.Combine(localAppData, "Microsoft", "WindowsApps", "pwsh.exe"),
                    @"C:\Program Files\PowerShell\7\pwsh.exe",
                    @"C:\Program Files (x86)\PowerShell\7\pwsh.exe"
                };

                foreach (var path in possiblePaths)
                {
                    if (File.Exists(path))
                        return path;
                }

                // PowerShell 5.1 (powershell.exe) を探す
                var system32 = Environment.GetFolderPath(Environment.SpecialFolder.System);
                var powershellPath = Path.Combine(system32, "WindowsPowerShell", "v1.0", "powershell.exe");
                if (File.Exists(powershellPath))
                    return powershellPath;

                // 環境変数PATHから探す
                var pathEnv = Environment.GetEnvironmentVariable("PATH");
                if (!string.IsNullOrEmpty(pathEnv))
                {
                    var paths = pathEnv.Split(Path.PathSeparator);
                    foreach (var path in paths)
                    {
                        var pwshPath = Path.Combine(path, "pwsh.exe");
                        if (File.Exists(pwshPath))
                            return pwshPath;

                        var psPath = Path.Combine(path, "powershell.exe");
                        if (File.Exists(psPath))
                            return psPath;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"GetPowerShellPath: Error getting PowerShell path: {ex.Message}");
            }

            return null;
        }

        /// <summary>
        /// ディレクトリ内のすべてのファイルをアーカイブに追加します（再帰的）
        /// </summary>
        private static void AddDirectoryToArchive(ZipWriter writer, string directoryPath, string archivePathPrefix)
        {
            // ディレクトリ内のファイルを追加
            foreach (var file in Directory.GetFiles(directoryPath))
            {
                var relativePath = Path.Combine(archivePathPrefix, Path.GetFileName(file)).Replace('\\', '/');
                using (var entryStream = File.OpenRead(file))
                {
                    writer.Write(relativePath, entryStream);
                }
            }

            // サブディレクトリを再帰的に処理
            foreach (var subDir in Directory.GetDirectories(directoryPath))
            {
                var subDirName = Path.GetFileName(subDir);
                var subDirArchivePath = Path.Combine(archivePathPrefix, subDirName).Replace('\\', '/');
                AddDirectoryToArchive(writer, subDir, subDirArchivePath);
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

