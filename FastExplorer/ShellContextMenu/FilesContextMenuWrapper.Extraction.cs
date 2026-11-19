using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using System.Windows.Input;
using System.Windows.Data;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using SharpCompress.Archives;
using SharpCompress.Readers;
using Wpf.Ui.Controls;
using MenuItem = Wpf.Ui.Controls.MenuItem;
using TextBlock = System.Windows.Controls.TextBlock;

namespace FastExplorer.ShellContextMenu;

public partial class FilesContextMenuWrapper
{
    internal enum ExtractionMode { ChooseDestination, Smart, Here, ChildFolder }
    private static readonly HashSet<ExplorerViewModel> ExtractingViews = [];

    internal static bool CanExtractArchives(string[] paths) => paths.Length > 0 && paths.All(IsZipFile);

    internal static Key ExtractionShortcutKey(KeyEventArgs e) => e.Key switch
    {
        Key.ImeProcessed => e.ImeProcessedKey,
        Key.System => e.SystemKey,
        _ => e.Key
    };

    internal static bool TryGetExtractionMode(Key key, ModifierKeys modifiers, out ExtractionMode mode)
    {
        mode = modifiers == (ModifierKeys.Control | ModifierKeys.Shift) ? ExtractionMode.Smart : ExtractionMode.ChooseDestination;
        return key == Key.E && modifiers is ModifierKeys.Control or (ModifierKeys.Control | ModifierKeys.Shift);
    }

    internal static void MakeExtractionGestureReadable(MenuItem item)
    {
        item.Loaded += (_, _) =>
        {
            item.ApplyTemplate();
            if (item.Template?.FindName("InputGesture", item) is not TextBlock gesture) return;
            // The library template uses disabled text and 11px even for enabled commands.
            gesture.SetBinding(TextBlock.ForegroundProperty, new Binding(nameof(item.Foreground)) { Source = item });
            gesture.SetBinding(TextBlock.FontSizeProperty, new Binding(nameof(item.FontSize)) { Source = item });
        };
    }

    private static MenuItem CreateExtractionMenu(string[] paths, Window owner, ExplorerViewModel? model,
        Brush background, Brush border, Brush foreground, Action? clicked, ContextMenu menu)
    {
        var parent = ActionItem(LocalizationHelper.GetString("Extract", "展開"), SymbolRegular.Document24,
            background, foreground, () => { });
        parent.Command = null;
        ConfigureArchiveSubmenu(parent, background, border, foreground);
        RegisterBuiltIn(parent, "BuiltIn.Extract");
        menu.PreviewKeyDown += (_, e) =>
        {
            // Popup keyboard routes do not pass through ExplorerPage or its host Window.
            if (e.Handled || !TryGetExtractionMode(ExtractionShortcutKey(e), Keyboard.Modifiers, out var mode) ||
                (mode == ExtractionMode.ChooseDestination && paths.Length != 1)) return;
            e.Handled = true;
            clicked?.Invoke();
            menu.IsOpen = false;
            _ = RunExtractionAsync(paths, mode, owner, model);
        };
        var labels = new[] { LocalizationHelper.GetString("ExtractFiles", "ファイルを展開"),
            LocalizationHelper.GetString("ExtractHereSmart", "ここに展開 (スマート)"),
            LocalizationHelper.GetString("ExtractHere", "ここに展開"),
            string.Format(LocalizationHelper.GetString("ExtractToChildFolder", "{0} へ展開"),
                paths.Length == 1 ? Path.GetFileNameWithoutExtension(paths[0]) : "*") };
        foreach (var mode in Enum.GetValues<ExtractionMode>())
        {
            var item = ActionItem(labels[(int)mode], SymbolRegular.Document24, background, foreground, () =>
            {
                clicked?.Invoke();
                menu.IsOpen = false;
                _ = RunExtractionAsync(paths, mode, owner, model);
            });
            item.IsEnabled = (mode != ExtractionMode.ChooseDestination || paths.Length == 1) &&
                (model == null || !ExtractingViews.Contains(model));
            item.InputGestureText = mode == ExtractionMode.ChooseDestination ? "Ctrl+E" :
                mode == ExtractionMode.Smart ? "Ctrl+Shift+E" : "";
            MakeExtractionGestureReadable(item);
            parent.Items.Add(item);
        }
        return parent;
    }

    // Files counts distinct first path components, including explicit empty directories.
    internal static bool NeedsSmartExtractionFolder(IEnumerable<string> keys) => keys
        .Select(key => key.Split(['/', '\\'])[0]).Distinct(StringComparer.Ordinal).Take(2).Count() > 1;

    [System.Runtime.InteropServices.DllImport("kernel32.dll", EntryPoint = "CreateDirectoryW", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
    [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Bool)]
    private static extern bool CreateExtractionDirectory(string path, IntPtr securityAttributes);

    private static string CreateUniqueExtractionFolder(string path)
    {
        FileTransfer.EnsureNoReparseAncestors(Path.GetDirectoryName(path)!);
        for (int index = 1; ; index++)
        {
            var candidate = index == 1 ? path : $"{path} ({index})";
            if (CreateExtractionDirectory(candidate, IntPtr.Zero)) return candidate;
            int error = System.Runtime.InteropServices.Marshal.GetLastWin32Error();
            if (error is not (80 or 183)) throw new System.ComponentModel.Win32Exception(error);
        }
    }

    internal static (bool Success, string[] CreatedFolders) ExtractArchiveForMode(string path, ExtractionMode mode,
        string destination, bool useExisting, string? password, Func<string[], bool> confirm,
        CancellationToken token, Action<long, long>? report)
    {
        token.ThrowIfCancellationRequested();
        using var archive = SharpCompress.Archives.Zip.ZipArchive.OpenArchive(path, new ReaderOptions { Password = password });
        bool child = mode == ExtractionMode.ChildFolder ||
            (mode == ExtractionMode.Smart && NeedsSmartExtractionFolder(archive.Entries.Select(e => e.Key ?? "")));
        if (child) destination = Path.Combine(destination, Path.GetFileNameWithoutExtension(path));
        bool createRoot = child || (mode == ExtractionMode.ChooseDestination && !useExisting);
        bool existed = !createRoot && Directory.Exists(destination);
        if (createRoot) destination = CreateUniqueExtractionFolder(Path.TrimEndingDirectorySeparator(Path.GetFullPath(destination)));
        var existingChildren = existed ? Directory.GetDirectories(destination).ToHashSet(StringComparer.OrdinalIgnoreCase) : [];
        var archiveChildren = archive.Entries.Select(e => (e.Key ?? "").Split(['/', '\\'])[0]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        bool success = false;
        try
        {
            // Throttle UI reports even for many small entries / large archives.
            var clock = System.Diagnostics.Stopwatch.StartNew();
            success = ExtractZipArchiveCancellable(archive, destination, confirm, token, (done, total) =>
            {
                if (clock.ElapsedMilliseconds < 75 && done != total) return;
                clock.Restart();
                report?.Invoke(done, total);
            });
            var created = !success ? [] : !existed ? new[] { destination } :
                Directory.GetDirectories(destination).Where(p => !existingChildren.Contains(p) && archiveChildren.Contains(Path.GetFileName(p))).ToArray();
            return (success, created);
        }
        finally
        {
            // Do not remove anything already present or containing published data.
            if (!success && !existed && Directory.Exists(destination) && !Directory.EnumerateFileSystemEntries(destination).Any())
                Directory.Delete(destination);
            FileOperationChanges.Notify(destination);
            if (Directory.Exists(destination)) FileOperationChanges.Notify(Directory.GetFileSystemEntries(destination));
        }
    }

    // Called by both the submenu and Ctrl+E / Ctrl+Shift+E.
    internal static async Task RunExtractionAsync(string[] paths, ExtractionMode mode, Window owner, ExplorerViewModel? model)
    {
        if (!CanExtractArchives(paths) || (mode == ExtractionMode.ChooseDestination && paths.Length != 1) ||
            (model != null && !ExtractingViews.Add(model))) return;
        int revision = model?.FolderPathRevision ?? 0;
        var created = new List<string>();
        try
        {
            using (FileOperationChanges.BeginBatch())
            foreach (var path in paths)
            {
                string destination = Path.GetDirectoryName(path)!;
                string? password = null;
                bool encrypted = await Task.Run(() =>
                {
                    using var archive = SharpCompress.Archives.Zip.ZipArchive.OpenArchive(path);
                    return archive.Entries.Any(e => e.IsEncrypted);
                });
                bool choose = mode == ExtractionMode.ChooseDestination;
                bool useExisting = false;
                if (choose || encrypted)
                {
                    var panel = new StackPanel();
                    var destinationBox = new System.Windows.Controls.TextBox
                    {
                        Text = Path.Combine(destination, Path.GetFileNameWithoutExtension(path)), MinWidth = 340
                    };
                    if (choose)
                    {
                        panel.Children.Add(new TextBlock { Text = LocalizationHelper.GetString("ExtractionDestination", "展開先") });
                        panel.Children.Add(destinationBox);
                        var browse = new System.Windows.Controls.Button { Content = LocalizationHelper.GetString("Browse", "参照…"), Margin = new Thickness(0, 8, 0, 8) };
                        browse.Click += (_, _) =>
                        {
                            var picker = new Microsoft.Win32.OpenFolderDialog();
                            if (picker.ShowDialog(owner) == true) { destinationBox.Text = picker.FolderName; useExisting = true; }
                        };
                        destinationBox.TextChanged += (_, _) => useExisting = false;
                        panel.Children.Add(browse);
                    }
                    var passwordBox = new System.Windows.Controls.PasswordBox { MinWidth = 340 };
                    if (encrypted)
                    {
                        panel.Children.Add(new TextBlock { Text = LocalizationHelper.GetString("ArchivePassword", "パスワード") });
                        panel.Children.Add(passwordBox);
                    }
                    var prompt = new Wpf.Ui.Controls.MessageBox { Owner = owner,
                        Title = LocalizationHelper.GetString("ExtractFiles", "ファイルを展開"), Content = panel,
                        PrimaryButtonText = LocalizationHelper.GetString("Extract", "展開"),
                        CloseButtonText = LocalizationHelper.GetString("Cancel", "キャンセル") };
                    FocusManager.SetFocusedElement(prompt, encrypted ? passwordBox : destinationBox);
                    if (await prompt.ShowCenteredAsync() != Wpf.Ui.Controls.MessageBoxResult.Primary) break;
                    password = passwordBox.Password;
                    if (choose)
                    {
                        destination = Path.GetFullPath(destinationBox.Text);
                        if (!Directory.Exists(Path.GetDirectoryName(destination)))
                            throw new DirectoryNotFoundException("展開先の親フォルダーが存在しません。");
                    }
                }
                var progress = new StoreUpdateProgressDialog(owner,
                    LocalizationHelper.GetString("ExtractFiles", "ファイルを展開"), LocalizationHelper.GetString("Cancel", "キャンセル"));
                string[] newFolders = [];
                bool success = await progress.RunAsync((status, token) =>
                {
                    status(Path.GetFileName(path));
                    var report = new Progress<double>(progress.ReportProgress);
                    return Task.Run(() =>
                    {
                        var result = ExtractArchiveForMode(path, mode, destination, useExisting, password, overwritten =>
                            owner.Dispatcher.InvokeAsync(async () =>
                                {
                                    var confirm = new Wpf.Ui.Controls.MessageBox { Owner = progress,
                                        Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                        Content = string.Format(LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback",
                                            "同じ名前のファイルが存在します。上書きしますか？\n\n送り側: {0}\n受け側: {1}"), path, string.Join(Environment.NewLine, overwritten)),
                                        PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                        CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                        DefaultFocusedButton = Wpf.Ui.Controls.MessageBoxButton.Close };
                                    return await confirm.ShowCenteredAsync() == Wpf.Ui.Controls.MessageBoxResult.Primary;
                                }).Task.Unwrap().GetAwaiter().GetResult(), token,
                                (done, total) => { if (total > 0) ((IProgress<double>)report).Report((double)done / total); });
                        newFolders = result.CreatedFolders;
                        return result.Success;
                    }, token);
                });
                if (!success) break;
                created.AddRange(newFolders);
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception error)
        {
            var message = new Wpf.Ui.Controls.MessageBox { Owner = owner,
                Title = LocalizationHelper.GetString("Error", "エラー"),
                Content = string.Format(LocalizationHelper.GetString("ExtractionError", "展開中にエラーが発生しました。\n{0}"), error.Message), CloseButtonText = "OK" };
            await message.ShowCenteredAsync();
        }
        finally
        {
            if (model != null)
            {
                ExtractingViews.Remove(model);
                var visible = created.Where(p => string.Equals(Path.GetDirectoryName(p),
                    Path.TrimEndingDirectorySeparator(model.CurrentPath), StringComparison.OrdinalIgnoreCase)).ToArray();
                if (revision == model.FolderPathRevision && visible.Length > 0)
                    model.AfterPasteRowsPublished(visible, () => owner.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle,
                        () => { if (revision == model.FolderPathRevision) FileListDialogFocus.RevealFolders(owner, model, visible); }));
            }
        }
    }

    private sealed class ExtractionReadStream(Stream source, CancellationToken token, Action<int> progress) : Stream
    {
        public override int Read(byte[] buffer, int offset, int count)
        {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, offset, count);
            progress(read);
            return read;
        }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class ZipExtractionProgress(CancellationToken token, Action<long> report) :
        IProgress<SharpCompress.Common.ProgressReport>
    {
        public void Report(SharpCompress.Common.ProgressReport value)
        {
            token.ThrowIfCancellationRequested();
            report(value.BytesTransferred);
        }
    }
}
