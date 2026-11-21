using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using CommunityToolkit.Mvvm.Input;
using Wpf.Ui.Controls;
using MenuItem = Wpf.Ui.Controls.MenuItem;
using ContextMenu = System.Windows.Controls.ContextMenu;
using TextBlock = System.Windows.Controls.TextBlock;
using RelayCommand = CommunityToolkit.Mvvm.Input.RelayCommand;

namespace FastExplorer.ShellContextMenu;

public partial class FilesContextMenuWrapper
{
    internal static WindowSettingsService? MenuSettings =>
        App.Services?.GetService(typeof(WindowSettingsService)) as WindowSettingsService;

    internal static Action<string> CopyPathsToClipboard { get; set; } = Clipboard.SetText;

    internal static Func<string[], string?, IntPtr, Task<FilesContextMenu?>> ShellMenuLoader { get; set; } =
        (paths, background, hwnd) => background != null
            ? FilesContextMenu.GetContextMenuForFolderBackground(background, hwnd)
            : FilesContextMenu.GetContextMenuForFiles(paths, 0);

    // IDs belong to operations, never to localized headers or transient Shell command IDs.
    internal static void RegisterBuiltIn(MenuItem item, string id) => item.Uid = id;

    private static MenuItem ActionItem(string header, SymbolRegular icon, Brush background, Brush foreground, Action action)
    {
        var item = new MenuItem { Header = header, Icon = new SymbolIcon { Symbol = icon },
            Background = background, Foreground = foreground, MinHeight = 32, Padding = new Thickness(8, 6, 8, 6),
            Command = new RelayCommand(action) };
        return item;
    }

    private static void AddSelectionCommands(ContextMenu menu, string[] paths, ExplorerViewModel? vm,
        Brush background, Brush foreground, Action? clicked, Action<string>? openFolder,
        Action<string>? openTab, Action<string>? openWindow, Action? rename)
    {
        void Add(string id, string label, SymbolRegular icon, Action action)
        {
            var item = ActionItem(label, icon, background, foreground, () =>
            {
                clicked?.Invoke();
                menu.IsOpen = false;
                action();
            });
            RegisterBuiltIn(item, id);
            menu.Items.Add(item);
        }
        if (paths.Length == 1 && Directory.Exists(paths[0]))
        {
            if (openFolder != null) Add("BuiltIn.Open", Helpers.LocalizationHelper.GetString("Open", "開く"), SymbolRegular.Folder24, () => openFolder(paths[0]));
            if (openTab != null) Add("BuiltIn.OpenInNewTab", "新しいタブで開く", SymbolRegular.Folder24, () => openTab(paths[0]));
            if (openWindow != null) Add("BuiltIn.OpenInNewWindow", "新しいウィンドウで開く", SymbolRegular.Folder24, () => openWindow(paths[0]));
            menu.Items.Add(new Separator());
        }
        // The existing clipboard commands retain their FileDrop / Preferred DropEffect behavior.
        if (vm != null)
        {
            Add("BuiltIn.Cut", Helpers.LocalizationHelper.GetString("Cut", "切り取り"), SymbolRegular.Cut24, () => vm.CutItemsCommand.Execute(null));
            Add("BuiltIn.Copy", Helpers.LocalizationHelper.GetString("Copy", "コピー"), SymbolRegular.Copy24, () => vm.CopyItemsCommand.Execute(null));
        }
        Add("BuiltIn.CopyPath", "パスをコピー", SymbolRegular.Copy24, () =>
        {
            try { CopyPathsToClipboard(string.Join(Environment.NewLine, paths)); }
            catch (System.Runtime.InteropServices.COMException) { }
            catch (UnauthorizedAccessException) { }
        });
        if (paths.Length == 1 && rename != null)
            Add("BuiltIn.Rename", Helpers.LocalizationHelper.GetString("Rename", "名前の変更"), SymbolRegular.Edit24, rename);
    }

    internal static void CompleteModernMenu(ContextMenu menu, string[] paths, string? backgroundPath,
        Window owner, int x, int y)
    {
        var background = menu.Background;
        var foreground = owner.TryFindResource("TextFillColorPrimaryBrush") as Brush ?? Brushes.Black;
        var candidates = menu.Items.OfType<MenuItem>().Where(i => i.Uid.StartsWith("BuiltIn.") && i.IsEnabled && i.Visibility == Visibility.Visible && i.Command?.CanExecute(i.CommandParameter) != false).ToArray();
        var favorites = new MenuItem { Header = "★ よく使う操作", Background = background, Foreground = foreground };
        favorites.SubmenuOpened += (_, _) => ApplySubmenuStyle(favorites, background, menu.BorderBrush, foreground);
        foreach (var id in MenuSettings?.GetSettings().ContextMenuFavorites ?? new List<string>())
        {
            var source = candidates.FirstOrDefault(i => i.Uid == id);
            // Recreate visuals; retain the original command / handlers.
            if (source == null) continue;
            // Tags own asynchronously generated visual children. Reuse their existing factory
            // rather than attempting to share or observe the original menu's WPF visuals.
            var copy = id == "BuiltIn.Tag"
                ? CreateTagAssignMenuItem(paths, background, menu.BorderBrush, foreground, owner, null, menu)
                : new MenuItem { Header = GetMenuLabel(source), Background = background, Foreground = foreground,
                    Command = source.Command, CommandParameter = source.CommandParameter };
            if (copy == null) continue;
            if (CloneMenuIcon(source) is { } icon) copy.Icon = icon;
            copy.Click += (_, e) =>
            {
                e.Handled = true;
                if (source.HasItems) return;
                if (source.Command == null) source.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, source));
                menu.IsOpen = false;
            };
            favorites.Items.Add(copy);
            if (id != "BuiltIn.Tag" && source.HasItems)
            {
                CloneFavoriteChildren(source, copy, menu);
                copy.SubmenuOpened += (_, e) =>
                {
                    if (!ReferenceEquals(e.OriginalSource, copy)) return;
                    ApplySubmenuStyle(copy, background, menu.BorderBrush, foreground);
                };
            }
        }
        var insert = menu.Items.OfType<MenuItem>().FirstOrDefault(i => i.Uid == "BuiltIn.Delete" || i.Uid == "BuiltIn.Properties");
        int index = insert == null ? menu.Items.Count : menu.Items.IndexOf(insert);
        if (favorites.HasItems) menu.Items.Insert(index++, favorites);
        var shell = new MenuItem { Header = "Shell extensions", Background = background, Foreground = foreground };
        AttachLazyShellMenu(shell, menu, paths, backgroundPath, owner);
        menu.Items.Insert(index, shell);
        if (MenuSettings?.GetSettings().ShowLegacyContextMenu != false)
        {
            menu.Items.Add(new Separator());
            var legacy = ActionItem("従来のWindowsメニューを表示", SymbolRegular.MoreHorizontal24, background, foreground, () =>
            {
                menu.IsOpen = false;
                if (backgroundPath != null) _ = ShowBackgroundContextMenuNativeAsync(backgroundPath, owner, x, y);
                else new ShellContextMenuService().ShowContextMenu(paths, new System.Windows.Interop.WindowInteropHelper(owner).Handle, x, y);
            });
            menu.Items.Add(legacy);
        }
        foreach (var item in menu.Items.OfType<MenuItem>())
            AlignMenuIcon(item);

        // Prevent adjacent / leading / trailing separators after contextual filtering.
        for (int i = menu.Items.Count - 1; i >= 0; i--)
            if (menu.Items[i] is Separator && (i == 0 || i == menu.Items.Count - 1 || menu.Items[i - 1] is Separator)) menu.Items.RemoveAt(i);
    }

    private static string GetMenuLabel(MenuItem item) => item.Header is Panel panel
        ? panel.Children.OfType<TextBlock>().FirstOrDefault()?.Text ?? item.Uid
        : item.Header?.ToString() ?? item.Uid;

    private static SymbolIcon? CloneMenuIcon(MenuItem item)
    {
        var icon = item.Icon as SymbolIcon ?? (item.Header as Panel)?.Children.OfType<SymbolIcon>().FirstOrDefault();
        return icon == null ? null : new SymbolIcon { Symbol = icon.Symbol };
    }

    private static void CloneFavoriteChildren(MenuItem source, MenuItem target, ContextMenu menu)
    {
        var children = source.Items.OfType<MenuItem>().ToArray();
        // Preserve the submenu role while replacing child visuals.
        if (children.Length == 0) return;
        int oldCount = target.Items.Count;
        foreach (var child in children)
        {
            var copy = new MenuItem { Header = GetMenuLabel(child), IsEnabled = child.IsEnabled,
                Background = menu.Background, Foreground = menu.Foreground,
                Command = child.Command, CommandParameter = child.CommandParameter };
            if (CloneMenuIcon(child) is { } icon) copy.Icon = icon;
            copy.Click += (_, e) =>
            {
                e.Handled = true;
                if (child.HasItems) return;
                if (child.Command == null) child.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, child));
                menu.IsOpen = false;
            };
            CloneFavoriteChildren(child, copy, menu);
            target.Items.Add(copy);
        }
        for (int i = oldCount - 1; i >= 0; i--) target.Items.RemoveAt(i);
    }

    private static void AttachLazyShellMenu(MenuItem parent, ContextMenu menu, string[] paths, string? backgroundPath, Window owner)
    {
        Helpers.ContextMenuPresentation.ApplyScope(parent, menu.Background, menu.BorderBrush, menu.Foreground);
        bool started = false, closed = false;
        FilesContextMenu? session = null;
        var supplementalSessions = new List<FilesContextMenu>();
        var invocations = new List<Task>();
        parent.Items.Add(new MenuItem { Header = "読み込み中...", IsEnabled = false });
        menu.Closed += async (_, _) =>
        {
            closed = true;
            try { await Task.WhenAll(invocations); }
            finally
            {
                session?.Dispose(); session = null;
                foreach (var supplemental in supplementalSessions) supplemental.Dispose();
                supplementalSessions.Clear();
            }
        };
        parent.SubmenuOpened += async (_, e) =>
        {
            if (!ReferenceEquals(e.OriginalSource, parent) || started || closed) return;
            started = true;
            try
            {
                var hwnd = new System.Windows.Interop.WindowInteropHelper(owner).Handle;
                // The existing service marshals all QueryContextMenu / InvokeCommand work to its own STA.
                session = await ShellMenuLoader(paths, backgroundPath, hwnd);
                if (closed) { session?.Dispose(); session = null; return; }
                if (session?.Items != null)
                    PopulateShellItems(parent, session, session.Items, menu, invocations,
                        backgroundPath == null ? null : LoadFolderSharingMenu);
                // Keep one child throughout replacement so WPF does not turn this header
                // into a leaf and dismiss the open submenu (or its parent menu).
                if (parent.Items.Count > 1) parent.Items.RemoveAt(0);
                else parent.Items[0] = new MenuItem { Header = "利用可能な拡張はありません", IsEnabled = false };
                ApplySubmenuStyle(parent, menu.Background, menu.BorderBrush, menu.Foreground);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(ex);
                session?.Dispose(); session = null;
                if (closed) return;
                parent.Items[0] = new MenuItem { Header = "読み込めませんでした。従来のWindowsメニューをご利用ください", IsEnabled = false };
            }
        };

        async Task<FilesContextMenu?> LoadFolderSharingMenu()
        {
            // Background handlers can expose an empty Windows.Share submenu. Its
            // commands belong to the folder item's session, including InvokeCommand.
            if (closed) return null;
            var supplemental = await ShellMenuLoader([backgroundPath!], null,
                new System.Windows.Interop.WindowInteropHelper(owner).Handle);
            if (closed) { supplemental?.Dispose(); return null; }
            if (supplemental != null) supplementalSessions.Add(supplemental);
            return supplemental;
        }
    }

    private static readonly HashSet<string> StandardShellVerbs = new(StringComparer.OrdinalIgnoreCase)
        { "open", "openas", "cut", "copy", "paste", "delete", "rename", "properties", "new", "refresh", "view", "arrange", "groupby" };

    private static void PopulateShellItems(MenuItem parent, FilesContextMenu session, List<Win32ContextMenuItem> items,
        ContextMenu menu, List<Task> invocations, Func<Task<FilesContextMenu?>>? folderSharingLoader = null)
    {
        foreach (var data in items)
        {
            // Owner-drawn entries require native rendering; preserve the legacy escape hatch.
            if ((data.Type & (0x800 | 0x100)) != 0 || string.IsNullOrWhiteSpace(data.Label) ||
                (data.CommandString != null && StandardShellVerbs.Contains(data.CommandString))) continue;
            var item = new MenuItem { Header = data.Label.Replace("&", ""), Background = menu.Background,
                Foreground = menu.Foreground, MinHeight = 32, Padding = new Thickness(8, 6, 8, 6),
                IsEnabled = (data.State & 3) == 0, IsChecked = (data.State & 8) != 0 };
            item.Icon = new ImageIcon { Source = DecodeShellItemIcon(data.Icon) };
            if (data.SubItems != null)
            {
                bool loaded = false;
                item.Items.Add(new MenuItem { Header = "読み込み中...", IsEnabled = false });
                item.SubmenuOpened += async (_, e) =>
                {
                    if (!ReferenceEquals(e.OriginalSource, item) || loaded) return;
                    loaded = true;
                    try
                    {
                        await session.LoadSubMenu(data.SubItems);
                        if (!menu.IsOpen) return;
                        var childSession = session;
                        var children = data.SubItems;
                        if (children.Count == 0 && folderSharingLoader != null &&
                            string.Equals(data.CommandString, "Windows.Share", StringComparison.OrdinalIgnoreCase))
                        {
                            var supplemental = await folderSharingLoader();
                            if (!menu.IsOpen) return;
                            var sharing = supplemental?.Items?.FirstOrDefault(candidate =>
                                string.Equals(candidate.CommandString, "Windows.Share", StringComparison.OrdinalIgnoreCase));
                            if (sharing?.SubItems != null)
                            {
                                await supplemental!.LoadSubMenu(sharing.SubItems);
                                if (!menu.IsOpen) return;
                                childSession = supplemental;
                                children = sharing.SubItems;
                            }
                        }
                        PopulateShellItems(item, childSession, children, menu, invocations);
                        if (item.Items.Count > 1) item.Items.RemoveAt(0);
                        else item.Items[0] = new MenuItem { Header = "利用可能な項目はありません", IsEnabled = false };
                        ApplySubmenuStyle(item, menu.Background, menu.BorderBrush, menu.Foreground);
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine(ex);
                        if (menu.IsOpen)
                            item.Items[0] = new MenuItem { Header = "読み込めませんでした。従来のWindowsメニューをご利用ください", IsEnabled = false };
                    }
                };
            }
            else
            {
                item.Click += (_, e) =>
                {
                    e.Handled = true;
                    // Record before closing: disposal must wait until InvokeCommand completes.
                    invocations.Add(session.InvokeItem(data.ID));
                    menu.IsOpen = false;
                };
            }
            AlignMenuIcon(item);
            parent.Items.Add(item);
        }
    }

    private static void AlignMenuIcon(MenuItem item)
    {
        var icon = item.Icon ??= new ImageIcon();
        icon.Width = 16;
        icon.Height = 16;
        // WPF UI gives submenu headers a 1-DIP border that leaf items lack.
        icon.Margin = new Thickness(item.HasItems ? 0 : 1, 0, 0, 0);
    }

    private static BitmapSource? DecodeShellItemIcon(byte[]? iconData)
    {
        if (iconData is not { Length: > 0 }) return null;

        try
        {
            using var stream = new MemoryStream(iconData);
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            bitmap.StreamSource = stream;
            bitmap.EndInit();
            bitmap.Freeze();
            return bitmap;
        }
        catch (Exception ex) when (ex is FormatException or IOException or NotSupportedException)
        {
            System.Diagnostics.Debug.WriteLine(ex);
            return null;
        }
    }
}
