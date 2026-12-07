using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Services;
using Wpf.Ui.Controls;
using Kernel32 = Vanara.PInvoke.Kernel32;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;
using TextBlock = System.Windows.Controls.TextBlock;
using TextBox = Wpf.Ui.Controls.TextBox;

namespace FastExplorer.Views.Windows;

internal static class CreateArchiveDialog
{
    internal static async Task<ArchiveCreation.Options?> ShowAsync(Window owner, string name,
        bool zipAvailable, bool sevenZipNativeAvailable)
    {
        var panel = new StackPanel { Width = 410 };
        var nameBox = new TextBox { Text = name };
        var format = Choices([".zip", ".7z"]);
        string[] levelLabels = [
            L("ArchiveLevelNone", "無圧縮"), L("ArchiveLevelFast", "最速"), L("ArchiveLevelLow", "低"),
            L("ArchiveLevelNormal", "標準"), L("ArchiveLevelHigh", "高"), L("ArchiveLevelUltra", "最高")
        ];
        var levels = new ComboBox { DisplayMemberPath = "Value", SelectedValuePath = "Key" };
        int[] splitSizes = [0, 10, 100, 650, 700, 1024, 2048, 4092, 4480, 5120, 8128, 23040];
        int[] dictionaries = [0, 1, 2, 4, 8, 16, 32, 64];
        int[] words = [0, 16, 24, 32, 48, 64, 128, 256];
        var split = Choices(splitSizes.Select(size => size == 0 ? L("ArchiveDoNotSplit", "分割しない") : $"{size:N0} MiB"));
        var dictionary = Choices(dictionaries.Select(size => size == 0 ? L("ArchiveAutomatic", "自動") : $"{size} MiB"));
        var word = Choices(words.Select(size => size == 0 ? L("ArchiveAutomatic", "自動") : size.ToString(CultureInfo.CurrentCulture)));
        var threads = Choices(new[] { L("ArchiveAutomatic", "自動") }.Concat(
            Enumerable.Range(1, Environment.ProcessorCount).Select(value => value.ToString(CultureInfo.CurrentCulture))));

        panel.Children.Add(Group(Row(L("Name", "名前"), nameBox)));
        panel.Children.Add(Group(
            Row(L("ArchiveFormat", "フォーマット"), format),
            Row(L("ArchiveCompressionLevel", "圧縮レベル"), levels),
            Row(L("ArchiveSplitSize", "分割サイズ"), split),
            Row(L("ArchiveDictionarySize", "辞書サイズ"), dictionary),
            Row(L("ArchiveWordSize", "単語のサイズ"), word),
            Row(L("ArchiveCpuThreads", "CPU スレッド数"), threads)));

        var password = new System.Windows.Controls.PasswordBox();
        var passwordRow = Row(L("ArchivePassword", "パスワード"), password);
        var encryptionExpander = new System.Windows.Controls.Expander
        {
            Header = L("ArchiveEncryption", "暗号化"),
            HorizontalContentAlignment = HorizontalAlignment.Stretch
        };
        panel.Children.Add(encryptionExpander);
        var nativeHint = new TextBlock { TextWrapping = TextWrapping.Wrap };
        ToolTipService.SetShowOnDisabled(threads, true);
        encryptionExpander.Content = Group(passwordRow, nativeHint);

        var estimatedMemory = new TextBlock();
        var availableMemory = new TextBlock();
        var memory = Group(estimatedMemory, availableMemory);
        panel.Children.Add(memory);
        var error = new TextBlock { TextWrapping = TextWrapping.Wrap, Visibility = Visibility.Collapsed };
        error.SetResourceReference(TextBlock.ForegroundProperty, "SystemFillColorCriticalBrush");
        panel.Children.Add(error);
        var dialog = new MessageBox
        {
            Owner = owner,
            Title = L("CreateArchive", "アーカイブを作成"),
            Content = panel,
            PrimaryButtonText = L("ArchiveCreateButton", "作成"),
            CloseButtonText = L("Cancel", "キャンセル"),
            DefaultFocusedButton = MessageBoxButton.Primary
        };

        ArchiveCreation.Level SelectedLevel() => levels.SelectedValue is ArchiveCreation.Level level
            ? level : ArchiveCreation.Level.Normal;

        void UpdateFormat()
        {
            var selectedLevel = SelectedLevel();
            ArchiveCreation.Level[] supported = format.SelectedIndex == (int)ArchiveCreation.Format.SevenZip
                ? Enum.GetValues<ArchiveCreation.Level>().Where(level => sevenZipNativeAvailable || level != ArchiveCreation.Level.None).ToArray()
                : [ArchiveCreation.Level.None, ArchiveCreation.Level.Fast, ArchiveCreation.Level.Normal, ArchiveCreation.Level.Ultra];
            levels.ItemsSource = supported.Select(level => KeyValuePair.Create(level, levelLabels[(int)level])).ToArray();
            levels.SelectedValue = supported.Contains(selectedLevel) ? selectedLevel : ArchiveCreation.Level.Normal;
            UpdateSettings();
        }

        bool IsSevenZip() => format.SelectedIndex == (int)ArchiveCreation.Format.SevenZip;
        bool NativeOptionsAvailable() => IsSevenZip() ? sevenZipNativeAvailable : zipAvailable;

        void UpdateSettings()
        {
            bool sevenZip = IsSevenZip();
            bool nativeAvailable = NativeOptionsAvailable();
            split.IsEnabled = sevenZip;
            dictionary.IsEnabled = word.IsEnabled = sevenZip && SelectedLevel() != ArchiveCreation.Level.None;
            threads.IsEnabled = password.IsEnabled = nativeAvailable;
            nativeHint.Visibility = nativeAvailable ? Visibility.Collapsed : Visibility.Visible;
            nativeHint.Text = sevenZip
                ? L("ArchiveNativeOptionsUnavailable", "暗号化と CPU スレッド数の指定には、7-Zip の標準インストールと同じフォルダー内の項目が必要です。")
                : L("ArchiveBundledZipUnavailable", "同梱の 7-Zip DLL を読み込めませんでした。");
            threads.ToolTip = nativeAvailable ? null : nativeHint.Text;
            bool encrypted = nativeAvailable && encryptionExpander.IsExpanded;
            memory.Visibility = sevenZip ? Visibility.Visible : Visibility.Collapsed;
            if (sevenZip)
            {
                long bytes = ArchiveCreation.EstimateSevenZipMemory(SelectedLevel(),
                    dictionary.IsEnabled ? dictionaries[dictionary.SelectedIndex] : 0, threads.SelectedIndex, encrypted);
                estimatedMemory.Text = LocalizationHelper.GetString("ArchiveEstimatedMemory",
                    "推定メモリ使用量: {0}", FormatMemory(bytes));
                var status = new Kernel32.MEMORYSTATUSEX
                {
                    dwLength = (uint)System.Runtime.InteropServices.Marshal.SizeOf<Kernel32.MEMORYSTATUSEX>()
                };
                string available = Kernel32.GlobalMemoryStatusEx(ref status) ? FormatMemory(status.ullAvailPhys) : "—";
                availableMemory.Text = LocalizationHelper.GetString("ArchiveAvailableMemory",
                    "利用可能なメモリの量: {0}", available);
            }
            string? validation = null;
            if (!sevenZip && !zipAvailable)
                validation = nativeHint.Text;
            else if (!FileSystemService.IsValidNewItemName(nameBox.Text) || nameBox.Text.Length + (sevenZip && split.SelectedIndex > 0 ? 7 : 4) > 255)
                validation = L("ArchiveInvalidName", "有効なアーカイブ名を入力してください。");
            else if (encrypted)
            {
                var secret = password.Password;
                if (secret.Length == 0 || secret.Any(char.IsControl))
                    validation = L("ArchiveInvalidPassword", "有効なパスワードを入力してください。");
                else if (!sevenZip && secret.Any(character => character > 0x7E))
                    validation = L("ArchiveZipPasswordAscii", "ZIP のパスワードには半角英数字または半角記号を使用してください。");
            }
            error.Text = validation;
            error.Visibility = validation == null ? Visibility.Collapsed : Visibility.Visible;
            dialog.IsPrimaryButtonEnabled = validation == null;
        }

        nameBox.TextChanged += (_, _) => UpdateSettings();
        format.SelectionChanged += (_, _) => { password.Clear(); UpdateFormat(); };
        levels.SelectionChanged += (_, _) => UpdateSettings();
        split.SelectionChanged += (_, _) => UpdateSettings();
        dictionary.SelectionChanged += (_, _) => UpdateSettings();
        threads.SelectionChanged += (_, _) => UpdateSettings();
        encryptionExpander.Expanded += (_, _) =>
        {
            UpdateSettings();
            if (NativeOptionsAvailable())
                dialog.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, () =>
                {
                    if (encryptionExpander.IsExpanded) password.Focus();
                });
        };
        encryptionExpander.Collapsed += (_, _) => { password.Clear(); UpdateSettings(); };
        password.PasswordChanged += (_, _) => UpdateSettings();
        dialog.Loaded += (_, _) =>
        {
            // WPF-UI measures the message box once. Let WPF track subsequent rows and validation text.
            dialog.SizeToContent = SizeToContent.Height;
            dialog.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, () =>
            {
                Keyboard.Focus(nameBox);
                nameBox.SelectAll();
            });
        };
        UpdateFormat();
        if (await dialog.ShowCenteredAsync() != MessageBoxResult.Primary) return null;
        return new ArchiveCreation.Options(nameBox.Text, (ArchiveCreation.Format)format.SelectedIndex,
            SelectedLevel(), split.IsEnabled ? splitSizes[split.SelectedIndex] : 0,
            dictionary.IsEnabled ? dictionaries[dictionary.SelectedIndex] : 0,
            word.IsEnabled ? words[word.SelectedIndex] : 0, NativeOptionsAvailable() ? threads.SelectedIndex : 0,
            NativeOptionsAvailable() && encryptionExpander.IsExpanded ? password.Password : null);
    }

    private static string FormatMemory(double bytes) => bytes >= 1024 * 1024 * 1024
        ? $"{bytes / (1024 * 1024 * 1024):N2} GiB" : $"{bytes / (1024 * 1024):N2} MiB";

    private static string L(string key, string japanese) => LocalizationHelper.GetString(key, japanese);

    private static ComboBox Choices(IEnumerable<string> values) =>
        new() { ItemsSource = values.ToArray(), SelectedIndex = 0, MinWidth = 150 };

    private static Grid Row(string label, Control field)
    {
        var row = new Grid { Margin = new Thickness(0, 4, 0, 4) };
        row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(155) });
        row.ColumnDefinitions.Add(new ColumnDefinition());
        row.Children.Add(new System.Windows.Controls.Label
        {
            Content = label, Target = field, Padding = new Thickness(0), VerticalAlignment = VerticalAlignment.Center
        });
        Grid.SetColumn(field, 1);
        row.Children.Add(field);
        return row;
    }

    private static Border Group(params UIElement[] elements)
    {
        var content = new StackPanel();
        foreach (var element in elements) content.Children.Add(element);
        var border = new Border
        {
            Child = content, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(6),
            Padding = new Thickness(12, 6, 12, 6), Margin = new Thickness(0, 0, 0, 8)
        };
        border.SetResourceReference(Border.BorderBrushProperty, "ControlStrokeColorDefaultBrush");
        return border;
    }
}
