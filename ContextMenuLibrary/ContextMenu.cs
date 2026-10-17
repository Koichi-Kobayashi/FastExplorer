using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;

#pragma warning disable CS9191 // 'ref' パラメーターは 'in' を使用すべきという警告を無効化（Marshal.QueryInterfaceはrefを要求）

namespace ContextMenuLibrary
{
    /// <summary>
    /// コンテキストメニューを処理するクラス（TablacusExplorerのCteContextMenuから移植）
    /// </summary>
    public class ContextMenu : IDisposable
    {
        private IContextMenu? _contextMenu;
        private IDataObject? _dataObject;
        private IntPtr _siteHandle = IntPtr.Zero;
        private bool _disposed = false;

        /// <summary>
        /// IContextMenuインターフェースからコンテキストメニューを作成
        /// </summary>
        public ContextMenu(IContextMenu contextMenu, IDataObject? dataObject = null)
        {
            _contextMenu = contextMenu ?? throw new ArgumentNullException(nameof(contextMenu));
            _dataObject = dataObject;
        }

        /// <summary>
        /// フォルダーと選択されたアイテムからコンテキストメニューを作成
        /// </summary>
        public static ContextMenu? CreateFromShellItems(
            IntPtr parentWindow,
            IShellFolder shellFolder,
            IEnumerable<IntPtr> selectedItems,
            IDataObject? dataObject = null,
            object? site = null)
        {
            if (shellFolder == null)
                throw new ArgumentNullException(nameof(shellFolder));
            if (selectedItems == null)
                throw new ArgumentNullException(nameof(selectedItems));

            var pidlList = new List<IntPtr>();
            foreach (var pidl in selectedItems)
            {
                pidlList.Add(pidl);
            }

            if (pidlList.Count == 0)
                return null;

            var selectedArray = pidlList.ToArray();
            var guidIContextMenu = new Guid("000214e4-0000-0000-c000-000000000046");
            shellFolder.GetUIObjectOf(
                parentWindow,
                (uint)selectedArray.Length,
                selectedArray,
                guidIContextMenu,
                IntPtr.Zero,
                out var ppv);

                if (ppv != IntPtr.Zero)
            {
                try
                {
                    var contextMenu = Marshal.GetObjectForIUnknown(ppv) as IContextMenu;
                    if (contextMenu != null)
                    {
                        var cm = new ContextMenu(contextMenu, dataObject);
                        if (site != null)
                        {
                            cm.SetSite(site);
                        }
                        return cm;
                    }
                }
                finally
                {
                    Marshal.Release(ppv);
                }
            }

            return null;
        }

        /// <summary>
        /// フォルダーの背景からコンテキストメニューを作成（何も選択されていない状態）
        /// </summary>
        public static ContextMenu? CreateFromFolderBackground(
            IntPtr parentWindow,
            IShellFolder shellFolder,
            IDataObject? dataObject = null,
            object? site = null)
        {
            if (shellFolder == null)
                throw new ArgumentNullException(nameof(shellFolder));

            try
            {
                var guidIContextMenu = new Guid("000214e4-0000-0000-c000-000000000046");
                shellFolder.CreateViewObject(parentWindow, guidIContextMenu, out var ppv);

                if (ppv != IntPtr.Zero)
                {
                    try
                    {
                        var contextMenu = Marshal.GetObjectForIUnknown(ppv) as IContextMenu;
                        if (contextMenu != null)
                        {
                            var cm = new ContextMenu(contextMenu, dataObject);
                            if (site != null)
                            {
                                cm.SetSite(site);
                            }
                            return cm;
                        }
                    }
                    finally
                    {
                        Marshal.Release(ppv);
                    }
                }
            }
            catch
            {
                // エラーが発生した場合はnullを返す
            }

            return null;
        }

        /// <summary>
        /// サイトを設定（IShellBrowser等）
        /// </summary>
        public void SetSite(object? site)
        {
            if (_contextMenu == null || site == null)
                return;

            try
            {
                Guid guidIObjectWithSite = new Guid("FC4801A3-2BA9-11CF-A229-00AA003D7352");
                var punk = Marshal.GetIUnknownForObject(_contextMenu);
                var hr = Marshal.QueryInterface(
                    punk,
                    ref guidIObjectWithSite,
                    out var ppv);

                try
                {
                    if (hr == 0 && ppv != IntPtr.Zero)
                    {
                        var objectWithSite = Marshal.GetObjectForIUnknown(ppv) as IObjectWithSite;
                        objectWithSite?.SetSite(site);
                    }
                }
                finally
                {
                    if (ppv != IntPtr.Zero)
                    {
                        Marshal.Release(ppv);
                    }
                    Marshal.Release(punk);
                }
            }
            catch
            {
                // サイト設定に失敗しても続行
            }
        }

        /// <summary>
        /// コンテキストメニューにアイテムを追加（QueryContextMenu）
        /// </summary>
        /// <param name="hMenu">メニューハンドル</param>
        /// <param name="indexMenu">メニューアイテムの開始インデックス</param>
        /// <param name="idCmdFirst">コマンドIDの開始値</param>
        /// <param name="idCmdLast">コマンドIDの終了値</param>
        /// <param name="uFlags">メニューフラグ</param>
        /// <returns>追加されたメニューアイテムのIDオフセット</returns>
        public int QueryContextMenu(
            IntPtr hMenu,
            uint indexMenu,
            uint idCmdFirst,
            uint idCmdLast,
            CMF uFlags)
        {
            if (_contextMenu == null)
                return unchecked((int)0x80004003); // E_POINTER

            try
            {
                return _contextMenu.QueryContextMenu(hMenu, indexMenu, idCmdFirst, idCmdLast, uFlags);
            }
            catch (Exception)
            {
                return Marshal.GetHRForLastWin32Error();
            }
        }

        /// <summary>
        /// メニューコマンドを実行（InvokeCommand）
        /// </summary>
        public int InvokeCommand(ref CMINVOKECOMMANDINFOEX pici)
        {
            if (_contextMenu == null)
                return unchecked((int)0x80004003); // E_POINTER

            try
            {
                return _contextMenu.InvokeCommand(ref pici);
            }
            catch (Exception)
            {
                return Marshal.GetHRForLastWin32Error();
            }
        }

        /// <summary>
        /// メニューコマンドを実行（簡易版）
        /// </summary>
        public int InvokeCommand(
            IntPtr hwnd,
            string? verb,
            string? parameters = null,
            string? directory = null,
            CMIC uFlags = CMIC.CMIC_MASK_FLAG_NO_UI)
        {
            if (_contextMenu == null)
                return unchecked((int)0x80004003); // E_POINTER

            var cmdInfo = new CMINVOKECOMMANDINFOEX
            {
                cbSize = (uint)Marshal.SizeOf<CMINVOKECOMMANDINFOEX>(),
                hwnd = hwnd,
                fMask = uFlags,
                nShow = ShowWindowCommand.SW_SHOWNORMAL
            };

            if (!string.IsNullOrEmpty(verb))
            {
                if (uint.TryParse(verb, out var verbId) && verbId <= ushort.MaxValue)
                {
                    cmdInfo.lpVerb = (IntPtr)verbId;
                }
                else
                {
                    cmdInfo.lpVerbW = verb;
                    cmdInfo.fMask |= CMIC.CMIC_MASK_UNICODE;
                }
            }

            if (!string.IsNullOrEmpty(parameters))
            {
                cmdInfo.lpParametersW = parameters;
                cmdInfo.fMask |= CMIC.CMIC_MASK_UNICODE;
            }

            if (!string.IsNullOrEmpty(directory))
            {
                // Some Shell extensions still read the ANSI member of the base structure.
                cmdInfo.lpDirectory = directory;
                cmdInfo.lpDirectoryW = directory;
                cmdInfo.fMask |= CMIC.CMIC_MASK_UNICODE;
            }

            return InvokeCommand(ref cmdInfo);
        }

        /// <summary>
        /// コマンド文字列を取得（GetCommandString）
        /// </summary>
        public string? GetCommandString(uint idCmd, GCS uFlags)
        {
            if (_contextMenu == null)
                return null;

            try
            {
                if ((uFlags & GCS.GCS_UNICODE) != 0)
                {
                    var buffer = new char[260];
                    unsafe
                    {
                        fixed (char* pBuffer = buffer)
                        {
                            var hr = _contextMenu.GetCommandString(
                                (IntPtr)idCmd,
                                uFlags,
                                IntPtr.Zero,
                                (IntPtr)pBuffer,
                                (uint)(buffer.Length * sizeof(char)));

                            if (hr >= 0)
                            {
                                return new string(buffer).TrimEnd('\0');
                            }
                        }
                    }
                }
                else
                {
                    var buffer = new byte[260];
                    unsafe
                    {
                        fixed (byte* pBuffer = buffer)
                        {
                            var hr = _contextMenu.GetCommandString(
                                (IntPtr)idCmd,
                                uFlags,
                                IntPtr.Zero,
                                (IntPtr)pBuffer,
                                (uint)buffer.Length);

                            if (hr >= 0)
                            {
                                return Encoding.Default.GetString(buffer).TrimEnd('\0');
                            }
                        }
                    }
                }
            }
            catch
            {
                // 例外を無視してnullを返す
            }

            return null;
        }

        /// <summary>
        /// メニューメッセージを処理（IContextMenu2/3対応）
        /// </summary>
        public IntPtr HandleMenuMsg(uint uMsg, IntPtr wParam, IntPtr lParam)
        {
            if (_contextMenu == null)
                return IntPtr.Zero;

            IntPtr lResult = IntPtr.Zero;

            try
            {
                Guid guidIContextMenu3 = new Guid("bcfce0a0-ec17-11d0-8d10-00a0c90f2719");
                var punk = Marshal.GetIUnknownForObject(_contextMenu);
                try
                {
                    var hr = Marshal.QueryInterface(punk, ref guidIContextMenu3, out var ppv3);

                    try
                    {
                        if (hr == 0 && ppv3 != IntPtr.Zero)
                        {
                            var cm3 = Marshal.GetObjectForIUnknown(ppv3) as IContextMenu3;
                            if (cm3 != null)
                            {
                                var result = cm3.HandleMenuMsg2(uMsg, wParam, lParam, out lResult);
                                if (result >= 0)
                                {
                                    return lResult;
                                }
                            }
                        }
                    }
                    finally
                    {
                        if (ppv3 != IntPtr.Zero)
                        {
                            Marshal.Release(ppv3);
                        }
                    }

                    Guid guidIContextMenu2 = new Guid("000214f4-0000-0000-c000-000000000046");
                    hr = Marshal.QueryInterface(punk, ref guidIContextMenu2, out var ppv2);

                    try
                    {
                        if (hr == 0 && ppv2 != IntPtr.Zero)
                        {
                            var cm2 = Marshal.GetObjectForIUnknown(ppv2) as IContextMenu2;
                            if (cm2 != null)
                            {
                                cm2.HandleMenuMsg(uMsg, wParam, lParam);
                            }
                        }
                    }
                    finally
                    {
                        if (ppv2 != IntPtr.Zero)
                        {
                            Marshal.Release(ppv2);
                        }
                    }
                }
                finally
                {
                    Marshal.Release(punk);
                }
            }
            catch
            {
                // 例外を無視
            }

            return lResult;
        }

        /// <summary>
        /// IContextMenuインターフェースへのアクセス
        /// </summary>
        public IContextMenu? NativeContextMenu => _contextMenu;

        /// <summary>
        /// IDataObjectインターフェースへのアクセス
        /// </summary>
        public IDataObject? DataObject => _dataObject;

        protected virtual void Dispose(bool disposing)
        {
            if (!_disposed)
            {
                if (disposing)
                {
                    // マネージドリソースの解放
                }

                // アンマネージドリソースの解放
                try
                {
                    if (_contextMenu != null)
                    {
                        Guid guidIObjectWithSite = new Guid("FC4801A3-2BA9-11CF-A229-00AA003D7352");
                        var punk = Marshal.GetIUnknownForObject(_contextMenu);
                        try
                        {
                            var hr = Marshal.QueryInterface(punk, ref guidIObjectWithSite, out var ppv);

                            try
                            {
                                if (hr == 0 && ppv != IntPtr.Zero)
                                {
                                    var objectWithSite = Marshal.GetObjectForIUnknown(ppv) as IObjectWithSite;
                                    objectWithSite?.SetSite(null);
                                }
                            }
                            finally
                            {
                                if (ppv != IntPtr.Zero)
                                {
                                    Marshal.Release(ppv);
                                }
                            }
                        }
                        finally
                        {
                            Marshal.Release(punk);
                        }
                    }
                }
                catch
                {
                    // 例外を無視
                }

                if (_contextMenu != null)
                {
                    Marshal.ReleaseComObject(_contextMenu);
                    _contextMenu = null;
                }

                if (_dataObject != null)
                {
                    Marshal.ReleaseComObject(_dataObject);
                    _dataObject = null;
                }

                _disposed = true;
            }
        }

        public void Dispose()
        {
            Dispose(disposing: true);
            GC.SuppressFinalize(this);
        }

        ~ContextMenu()
        {
            Dispose(disposing: false);
        }
    }
}

#pragma warning restore CS9191

