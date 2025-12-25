// Copyright (c) Files Community
// Licensed under the MIT License.

using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using Vanara.InteropServices;
using Vanara.PInvoke;
using Vanara.Windows.Shell;
using Windows.Win32;
using Windows.Win32.Graphics.Gdi;
using Windows.Win32.UI.WindowsAndMessaging;
using static Vanara.PInvoke.Shell32;
using Bitmap = System.Drawing.Bitmap;
using Image = System.Drawing.Image;

namespace FastExplorer.ShellContextMenu
{
    /// <summary>
    /// Provides a helper for Win32 context menu.
    /// Windowsのシェルコンテキストメニューを取得・表示するためのヘルパークラスです。
    /// ファイルとフォルダーで自動的に異なるメニューが取得されます。
    /// </summary>
    public partial class FilesContextMenu : Win32ContextMenu, IDisposable
    {
        private Shell32.IContextMenu? _cMenu;

        private User32.SafeHMENU? _hMenu;

        private readonly ThreadWithMessageQueue _owningThread;

        private readonly Func<string, bool>? _itemFilter;

        private readonly Dictionary<List<Win32ContextMenuItem>, Action> _loadSubMenuActions;

        // To detect redundant calls
        private bool disposedValue = false;

        public List<string> ItemsPath { get; }

        public User32.SafeHMENU? MenuHandle => _hMenu;

        private FilesContextMenu(Shell32.IContextMenu cMenu, User32.SafeHMENU hMenu, IEnumerable<string> itemsPath, ThreadWithMessageQueue owningThread, Func<string, bool>? itemFilter)
        {
            _cMenu = cMenu;
            _hMenu = hMenu;
            _owningThread = owningThread;
            _itemFilter = itemFilter;
            _loadSubMenuActions = [];

            ItemsPath = itemsPath.ToList();
            Items = [];
        }

        public async static Task<bool> InvokeVerb(string verb, params string[] filePaths)
        {
            using var cMenu = await GetContextMenuForFiles(filePaths, 0x00000001); // CMF_DEFAULTONLY

            return cMenu is not null && await cMenu.InvokeVerb(verb);
        }

        public async Task<bool> InvokeVerb(string? verb)
        {
            if (string.IsNullOrEmpty(verb))
                return false;

            var item = Items?.FirstOrDefault(x => x.CommandString == verb);
            if (item is not null && item.ID >= 0)
                // Prefer invocation by ID
                return await InvokeItem(item.ID).ConfigureAwait(false);

            try
            {
                var pici = new Shell32.CMINVOKECOMMANDINFOEX
                {
                    lpVerb = new SafeResourceId(verb, CharSet.Ansi),
                    nShow = ShowWindowCommand.SW_SHOWNORMAL,
                };

                pici.cbSize = (uint)Marshal.SizeOf(pici);

                if (_cMenu is null)
                {
                    return false;
                }

                await _owningThread.PostMethod(() => _cMenu.InvokeCommand(pici)).ConfigureAwait(false);

                // BringToForegroundは削除（不要なウィンドウが表示される問題を回避）

                return true;
            }
            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine(ex);
            }

            return false;
        }

        public async Task<bool> InvokeItem(int itemID, string? workingDirectory = null)
        {
            if (itemID < 0)
                return false;

            // 既に破棄されている場合は処理しない
            if (disposedValue)
            {
                System.Diagnostics.Debug.WriteLine("InvokeItem: FilesContextMenu is already disposed");
                return false;
            }

            // _cMenuがnullの場合は処理しない
            if (_cMenu == null)
            {
                System.Diagnostics.Debug.WriteLine("InvokeItem: _cMenu is null");
                return false;
            }

            try
            {
                var pici = new Shell32.CMINVOKECOMMANDINFOEX
                {
                    lpVerb = Macros.MAKEINTRESOURCE(itemID),
                    nShow = ShowWindowCommand.SW_SHOWNORMAL,
                };

                pici.cbSize = (uint)Marshal.SizeOf(pici);
                if (workingDirectory is not null)
                    pici.lpDirectoryW = workingDirectory;

                // メニュー実行を実行スレッドで実行し、結果を待つ
                // ConfigureAwait(false)を使用して、同期コンテキストに戻らないようにする（UIブロッキングを回避）
                await _owningThread.PostMethod(() =>
                {
                    // 実行中に破棄された場合は例外をスロー
                    if (disposedValue || _cMenu == null)
                    {
                        throw new ObjectDisposedException(nameof(FilesContextMenu));
                    }
                    _cMenu.InvokeCommand(pici);
                }).ConfigureAwait(false);

                // BringToForegroundは削除（不要なウィンドウが表示される問題を回避）

                return true;
            }
            catch (OperationCanceledException)
            {
                // 操作がキャンセルされた場合は無視
                System.Diagnostics.Debug.WriteLine("InvokeItem: Operation was canceled");
                return false;
            }
            catch (ObjectDisposedException)
            {
                // 既に破棄されている場合は無視
                System.Diagnostics.Debug.WriteLine("InvokeItem: FilesContextMenu was disposed");
                return false;
            }
            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine($"InvokeItem: {ex}");
                return false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"InvokeItem: Unexpected error: {ex}");
                return false;
            }
        }

        private async Task<bool> InvokeItemInternal(Shell32.CMINVOKECOMMANDINFOEX pici, List<Vanara.PInvoke.HWND> currentWindows)
        {
            // currentWindowsパラメータは未使用（BringToForegroundを削除したため）
            try
            {
                await _owningThread.PostMethod(() =>
                {
                    // 実行中に破棄された場合は例外をスロー
                    if (disposedValue || _cMenu == null)
                    {
                        throw new ObjectDisposedException(nameof(FilesContextMenu));
                    }
                    _cMenu.InvokeCommand(pici);
                }).ConfigureAwait(false);

                // BringToForegroundは削除（不要なウィンドウが表示される問題を回避）

                return true;
            }
            catch (OperationCanceledException)
            {
                // 操作がキャンセルされた場合は無視
                System.Diagnostics.Debug.WriteLine("InvokeItemInternal: Operation was canceled");
                return false;
            }
            catch (ObjectDisposedException)
            {
                // 既に破棄されている場合は無視
                System.Diagnostics.Debug.WriteLine("InvokeItemInternal: FilesContextMenu was disposed");
                return false;
            }
            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine($"InvokeItemInternal: {ex}");
                return false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"InvokeItemInternal: Unexpected error: {ex}");
                return false;
            }
        }

        /// <summary>
        /// メニュー関連のWindowsメッセージをIContextMenu2/3に転送します。
        /// </summary>
        /// <param name="hwnd">ウィンドウハンドル</param>
        /// <param name="msg">メッセージID</param>
        /// <param name="wParam">WPARAM</param>
        /// <param name="lParam">LPARAM</param>
        /// <param name="handled">メッセージが処理されたかどうか</param>
        /// <returns>メッセージ処理の結果</returns>
        public IntPtr ForwardMenuMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            handled = false;

            // IContextMenu3 優先（TortoiseGit 等はこちらが重要）
            if (_cMenu is Shell32.IContextMenu3 cm3)
            {
                // Vanara の IContextMenu3 は out nint (IntPtr) を要求する
                nint result;
                cm3.HandleMenuMsg2((uint)msg, wParam, lParam, out result);

                // ★WM_MENUCHAR などは result が意味を持つ
                // ★それ以外は「処理した」とみなして true にするのが実用上OK
                handled = true;
                return (IntPtr)result;
            }

            // IContextMenu2
            if (_cMenu is Shell32.IContextMenu2 cm2)
            {
                cm2.HandleMenuMsg((uint)msg, wParam, lParam);
                handled = true;
                return IntPtr.Zero;
            }

            return IntPtr.Zero;
        }

        /// <summary>
        /// Shows the native Windows context menu using TrackPopupMenuEx
        /// </summary>
        /// <param name="ownerHwnd">Owner window handle</param>
        /// <param name="x">X coordinate in screen coordinates</param>
        /// <param name="y">Y coordinate in screen coordinates</param>
        /// <returns>Selected menu item ID, or 0 if cancelled</returns>
        public async Task<uint> ShowNativeMenu(IntPtr ownerHwnd, int x, int y)
        {
            System.Diagnostics.Debug.WriteLine(
                $"ShowNativeMenu: ownerHwnd=0x{ownerHwnd.ToInt64():X}, x={x}, y={y}");

            if (disposedValue || _hMenu == null || _hMenu.IsInvalid || _cMenu == null)
            {
                System.Diagnostics.Debug.WriteLine("ShowNativeMenu: invalid state");
                return 0;
            }

            const uint idCmdFirst = 1;

            // ★ 1) TrackPopupMenuEx は必ず UI スレッドで
            uint selected = await System.Windows.Application.Current.Dispatcher
                .InvokeAsync(() =>
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"ShowNativeMenu: TrackPopupMenuEx hMenu=0x{_hMenu.DangerousGetHandle().ToInt64():X}");

                    return User32.TrackPopupMenuEx(
                        _hMenu,
                        User32.TrackPopupMenuFlags.TPM_RETURNCMD |
                        User32.TrackPopupMenuFlags.TPM_RIGHTBUTTON,
                        x,
                        y,
                        ownerHwnd,
                        null!);
                });

            System.Diagnostics.Debug.WriteLine($"ShowNativeMenu: selected={selected}");

            if (selected == 0)
                return 0;

            // 実行中に破棄されていないか再確認
            if (disposedValue || _cMenu == null)
                return 0;

            // ★ 2) InvokeCommand は COM 所有スレッドで
            int itemID = (int)(selected - idCmdFirst);

            var pici = new Shell32.CMINVOKECOMMANDINFOEX
            {
                lpVerb = Macros.MAKEINTRESOURCE(itemID),
                nShow = ShowWindowCommand.SW_SHOWNORMAL,
                cbSize = (uint)Marshal.SizeOf<Shell32.CMINVOKECOMMANDINFOEX>(),
            };

            try
            {
                await _owningThread.PostMethod(() =>
                {
                    if (!disposedValue && _cMenu != null)
                    {
                        _cMenu.InvokeCommand(pici);
                    }
                }).ConfigureAwait(false);
            }
            catch (Exception ex) when (ex is COMException or UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine($"ShowNativeMenu: InvokeCommand failed: {ex}");
            }

            return selected;
        }


        /// <summary>
        /// Gets the Windows shell context menu for the specified file paths.
        /// Windowsのシェルコンテキストメニューを取得します。
        /// ファイルとフォルダーで自動的に異なるメニューが取得されます。
        /// </summary>
        /// <param name="filePathList">Array of file paths (ファイルパスの配列)</param>
        /// <param name="flags">Context menu flags (コンテキストメニューフラグ)</param>
        /// <param name="itemFilter">Optional filter for menu items (メニュー項目のフィルター)</param>
        /// <returns>FilesContextMenu instance or null (FilesContextMenuインスタンスまたはnull)</returns>
        public async static Task<FilesContextMenu?> GetContextMenuForFiles(string[] filePathList, uint flags, Func<string, bool>? itemFilter = null)
        {
            var owningThread = new ThreadWithMessageQueue();

            return await owningThread.PostMethod<FilesContextMenu>(() =>
            {
                var shellItems = new List<ShellItem>();

                try
                {
                    // ShellItemはファイルパスから自動的にファイル/フォルダーを判定し、
                    // Windowsのシェルが提供する適切なコンテキストメニューを取得します
                    foreach (var filePathItem in filePathList.Where(x => !string.IsNullOrEmpty(x)))
                        shellItems.Add(new ShellItem(filePathItem));

                    return GetContextMenuForFiles([.. shellItems], flags, owningThread, itemFilter);
                }
                catch
                {
                    // Return empty context menu
                    return null;
                }
                finally
                {
                    foreach (var item in shellItems)
                        item.Dispose();
                }
            });
        }

        /// <summary>
        /// フォルダーの空領域（背景）を右クリックしたときのコンテキストメニューを取得します。
        /// 新規作成などのメニュー項目が含まれます。
        /// CreateViewObjectを使用して背景メニューを取得します。
        /// </summary>
        /// <param name="folderPath">メニューを取得するフォルダーのパス。</param>
        /// <param name="ownerHwnd">オーナーウィンドウのハンドル。</param>
        /// <param name="flags">コンテキストメニューフラグ。</param>
        /// <param name="itemFilter">メニュー項目のフィルター（オプション）。</param>
        /// <returns>FilesContextMenuインスタンスまたはnull。</returns>
        public async static Task<FilesContextMenu?> GetContextMenuForFolderBackground(
            string folderPath,
            IntPtr ownerHwnd,
            uint flags = 0x00000000,
            Func<string, bool>? itemFilter = null)
        {
            System.Diagnostics.Debug.WriteLine($"flags={(CMF)flags}");
            if (string.IsNullOrEmpty(folderPath))
                return null;

            var owningThread = new ThreadWithMessageQueue();

            return await owningThread.PostMethod<FilesContextMenu>(() =>
            {
                PIDL? pidlFolder = null;
                try
                {
                    // 1) folderPath -> PIDL
                    // SHParseDisplayName は "パス文字列" を PIDL に変換できる
                    IBindCtx? bindCtx = null; // IntPtr.Zero ではなく null
                    HRESULT hr = SHParseDisplayName(
                        folderPath,
                        IntPtr.Zero,
                        out PIDL pidl,        // out IntPtr ではなく out PIDL
                        0,
                        out SFGAO attrs);
                    
                    if (hr.Failed)
                    {
                        return null;
                    }
                    
                    pidlFolder = pidl;

                    // 2) Desktop IShellFolder
                    hr = SHGetDesktopFolder(out IShellFolder desktop);
                    if (hr.Failed)
                    {
                        return null;
                    }

                    try
                    {
                        // 3) Desktop から目的フォルダに Bind（IShellFolder を得る）
                        Guid iidIShellFolder = typeof(IShellFolder).GUID;
                        hr = desktop.BindToObject(pidl, null, ref iidIShellFolder, out object folderObj);
                        if (hr.Failed || folderObj == null)
                        {
                            return null;
                        }

                        var folder = (IShellFolder)folderObj;

                        try
                        {
                            // 4) "フォルダー自身（背景）" の IContextMenu を CreateViewObject で取得
                            //    ※ GetUIObjectOf は "子アイテム" 用が主。背景は CreateViewObject が定番。
                            Guid iidIContextMenu = typeof(IContextMenu).GUID;
                            hr = folder.CreateViewObject(ownerHwnd, ref iidIContextMenu, out object cmObj);
                            if (hr.Failed || cmObj == null)
                            {
                                return null;
                            }

                            IContextMenu menu = (IContextMenu)cmObj;
                            var hMenu = User32.CreatePopupMenu();
                            menu.QueryContextMenu(hMenu, 0, 1, 0x7FFF, (CMF)flags);
                            var contextMenu = new FilesContextMenu(menu, hMenu, new[] { folderPath }, owningThread, itemFilter);
                            if (contextMenu.Items is not null)
                            {
                                contextMenu.EnumMenuItems(hMenu, contextMenu.Items);
                            }

                            return contextMenu;
                        }
                        finally
                        {
                            if (folder != null && Marshal.IsComObject(folder))
                            {
                                Marshal.ReleaseComObject(folder);
                            }
                        }
                    }
                    finally
                    {
                        if (desktop != null && Marshal.IsComObject(desktop))
                        {
                            Marshal.ReleaseComObject(desktop);
                        }
                    }
                }
                catch (COMException)
                {
                    // Return empty context menu
                    return null;
                }
                finally
                {
                    // PIDL 解放
                    pidlFolder?.Dispose();
                }
            });
        }

        public async static Task<FilesContextMenu?> GetContextMenuForFiles(ShellItem[] shellItems, uint flags, Func<string, bool>? itemFilter = null)
        {
            var owningThread = new ThreadWithMessageQueue();

            return await owningThread.PostMethod<FilesContextMenu>(() => GetContextMenuForFiles(shellItems, flags, owningThread, itemFilter));
        }

        private static FilesContextMenu? GetContextMenuForFiles(ShellItem[] shellItems, uint flags, ThreadWithMessageQueue owningThread, Func<string, bool>? itemFilter = null)
        {
            if (!shellItems.Any())
                return null;

            try
            {
                // NOTE: The items are all in the same folder
                using var sf = shellItems[0].Parent;
                if (sf is null)
                {
                    return null;
                }

                Shell32.IContextMenu menu = sf.GetChildrenUIObjects<Shell32.IContextMenu>(default, shellItems);
                var hMenu = User32.CreatePopupMenu();
                menu.QueryContextMenu(hMenu, 0, 1, 0x7FFF, (Shell32.CMF)flags);
                var contextMenu = new FilesContextMenu(menu, hMenu, shellItems.Select(x => x.ParsingName).Where(x => x is not null)!, owningThread, itemFilter);
                if (contextMenu.Items is not null)
                {
                    contextMenu.EnumMenuItems(hMenu, contextMenu.Items);
                }

                return contextMenu;
            }
            catch (COMException)
            {
                // Return empty context menu
                return null;
            }
        }

        private void EnumMenuItems(Vanara.PInvoke.HMENU hMenu, List<Win32ContextMenuItem> menuItemsResult, bool loadSubenus = false)
        {
            var itemCount = User32.GetMenuItemCount(hMenu);

            var menuItemInfo = new User32.MENUITEMINFO()
            {
                fMask =
                    User32.MenuItemInfoMask.MIIM_BITMAP |
                    User32.MenuItemInfoMask.MIIM_FTYPE |
                    User32.MenuItemInfoMask.MIIM_STRING |
                    User32.MenuItemInfoMask.MIIM_ID |
                    User32.MenuItemInfoMask.MIIM_SUBMENU,
            };

            menuItemInfo.cbSize = (uint)Marshal.SizeOf(menuItemInfo);

            for (uint index = 0; index < itemCount; index++)
            {
                var menuItem = new ContextMenuItem();
                var container = new SafeCoTaskMemString(512);
                var cMenu2 = _cMenu as Shell32.IContextMenu2;

                menuItemInfo.dwTypeData = (IntPtr)container;

                // See also, https://devblogs.microsoft.com/oldnewthing/20040928-00/?p=37723
                menuItemInfo.cch = (uint)container.Capacity - 1;

                var result = User32.GetMenuItemInfo(hMenu, index, true, ref menuItemInfo);
                if (!result)
                {
                    container.Dispose();
                    continue;
                }

                menuItem.Type = (uint)menuItemInfo.fType;

                // wID - idCmdFirst
                menuItem.ID = (int)(menuItemInfo.wID - 1);

                // MFT_STRING = 0x00000000
                if ((menuItem.Type & 0x000000FF) == 0)
                {
                    System.Diagnostics.Debug.WriteLine("Item {0} ({1}): {2}", index, menuItemInfo.wID, menuItemInfo.dwTypeData);

                    menuItem.Label = menuItemInfo.dwTypeData;
                    if (_cMenu is not null)
                    {
                        menuItem.CommandString = GetCommandString(_cMenu, menuItemInfo.wID - 1);
                    }

                    if (_itemFilter is not null && menuItem.CommandString is not null && menuItem.Label is not null && (_itemFilter(menuItem.CommandString) || _itemFilter(menuItem.Label)))
                    {
                        // Skip items implemented in UWP
                        container.Dispose();
                        continue;
                    }

                    if (menuItemInfo.hbmpItem != HBITMAP.NULL && !Enum.IsDefined(typeof(HBITMAP_HMENU), ((IntPtr)menuItemInfo.hbmpItem).ToInt64()))
                    {
                        using System.Drawing.Bitmap? bitmap = Win32Helper.GetBitmapFromHBitmap(menuItemInfo.hbmpItem);

                        if (bitmap is not null)
                        {
                            // Make the icon background transparent
                            bitmap.MakeTransparent();

                            // ImageConverterを使用（最適化済みの実装）
                            byte[]? bitmapData = new System.Drawing.ImageConverter().ConvertTo(bitmap, typeof(byte[])) as byte[];
                            if (bitmapData is not null)
                            {
                                menuItem.Icon = bitmapData;
                            }
                        }
                    }

                    if (menuItemInfo.hSubMenu != Vanara.PInvoke.HMENU.NULL)
                    {
                        System.Diagnostics.Debug.WriteLine("Item {0}: has submenu", index);
                        var subItems = new List<Win32ContextMenuItem>();
                        var hSubMenu = menuItemInfo.hSubMenu;

                        if (loadSubenus)
                            LoadSubMenu();
                        else
                            _loadSubMenuActions.Add(subItems, LoadSubMenu);

                        menuItem.SubItems = subItems;

                        System.Diagnostics.Debug.WriteLine("Item {0}: done submenu", index);

                        void LoadSubMenu()
                        {
                            try
                            {
                                cMenu2?.HandleMenuMsg((uint)User32.WindowMessage.WM_INITMENUPOPUP, (IntPtr)hSubMenu, new IntPtr(index));
                            }
                            catch (Exception ex) when (ex is InvalidCastException or ArgumentException)
                            {
                                // TODO: Investigate why this exception happen
                                System.Diagnostics.Debug.WriteLine(ex);
                            }
                            catch (Exception ex) when (ex is COMException or NotImplementedException)
                            {
                                // Only for dynamic/owner drawn? (open with, etc)
                            }

                            EnumMenuItems(hSubMenu, subItems, true);
                        }
                    }
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine("Item {0}: {1}", index, menuItemInfo.fType.ToString());
                }

                container.Dispose();
                menuItemsResult.Add(menuItem);
            }
        }

        public Task<bool> LoadSubMenu(List<Win32ContextMenuItem> subItems)
        {
            // 既に破棄されている場合は処理しない
            if (disposedValue)
            {
                System.Diagnostics.Debug.WriteLine("LoadSubMenu: FilesContextMenu is already disposed");
                return Task.FromResult(false);
            }

            if (_loadSubMenuActions.Remove(subItems, out var loadSubMenuAction))
            {
                return _owningThread.PostMethod<bool>(() =>
                {
                    try
                    {
                        // 実行中に破棄された場合は例外をスロー
                        if (disposedValue)
                        {
                            throw new ObjectDisposedException(nameof(FilesContextMenu));
                        }
                        loadSubMenuAction!();
                        return true;
                    }
                    catch (OperationCanceledException)
                    {
                        // 操作がキャンセルされた場合は無視
                        System.Diagnostics.Debug.WriteLine("LoadSubMenu: Operation was canceled");
                        return false;
                    }
                    catch (ObjectDisposedException)
                    {
                        // 既に破棄されている場合は無視
                        System.Diagnostics.Debug.WriteLine("LoadSubMenu: FilesContextMenu was disposed");
                        return false;
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"LoadSubMenu: Error: {ex}");
                        return false;
                    }
                });
            }
            else
            {
                return Task.FromResult(false);
            }
        }

        private static string? GetCommandString(Shell32.IContextMenu cMenu, uint offset, Shell32.GCS flags = Shell32.GCS.GCS_VERBW)
        {
            // A workaround to avoid an AccessViolationException on some items,
            // notably the "Run with graphic processor" menu item of NVIDIA cards
            if (offset > 5000)
            {
                return null;
            }

            SafeCoTaskMemString? commandString = null;

            try
            {
                commandString = new SafeCoTaskMemString(512);
                cMenu.GetCommandString(new IntPtr(offset), flags, IntPtr.Zero, commandString, (uint)commandString.Capacity - 1);
                System.Diagnostics.Debug.WriteLine("Verb {0}: {1}", offset, commandString);

                return commandString.ToString();
            }
            catch (Exception ex) when (ex is InvalidCastException or ArgumentException)
            {
                // TODO: Investigate why this exception happen
                System.Diagnostics.Debug.WriteLine(ex);

                return null;
            }
            catch (Exception ex) when (ex is COMException or NotImplementedException)
            {
                // Not every item has an associated verb
                return null;
            }
            finally
            {
                commandString?.Dispose();
            }
        }

        protected virtual void Dispose(bool disposing)
        {
            if (!disposedValue)
            {
                // 破棄フラグを設定（新しいタスクの開始を防ぐ）
                disposedValue = true;

                if (disposing)
                {
                    // TODO: Dispose managed state (managed objects)
                    if (Items is not null)
                    {
                        foreach (var si in Items)
                        {
                            (si as IDisposable)?.Dispose();
                        }

                        Items = null;
                    }
                }

                // TODO: Free unmanaged resources (unmanaged objects) and override a finalizer below
                if (_hMenu is not null)
                {
                    User32.DestroyMenu(_hMenu);
                    _hMenu = null;
                }
                if (_cMenu is not null)
                {
                    Marshal.ReleaseComObject(_cMenu);
                    _cMenu = null;
                }

                _owningThread.Dispose();
            }
        }

        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        ~FilesContextMenu()
        {
            Dispose(false);
        }
    }
}

