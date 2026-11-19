using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Services;
using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;
using TextBlock = System.Windows.Controls.TextBlock;
using TextBox = Wpf.Ui.Controls.TextBox;

namespace FastExplorer.Views.Windows;

internal static class CreateArchiveDialog
{
    internal static async Task<ArchiveCreation.Options?> ShowAsync(Window owner, string name, bool nativeAvailable)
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
        threads.IsEnabled = nativeAvailable;

        panel.Children.Add(Group(Row(L("Name", "名前"), nameBox)));
        panel.Children.Add(Group(
            Row(L("ArchiveFormat", "フォーマット"), format),
            Row(L("ArchiveCompressionLevel", "圧縮レベル"), levels),
            Row(L("ArchiveSplitSize", "分割サイズ"), split),
            Row(L("ArchiveDictionarySize", "辞書サイズ"), dictionary),
            Row(L("ArchiveWordSize", "単語のサイズ"), word),
            Row(L("ArchiveCpuThreads", "CPU スレッド数"), threads)));

        var usePassword = new System.Windows.Controls.CheckBox { Content = L("ArchiveUsePassword", "パスワードを使用する") };
        var password = new System.Windows.Controls.PasswordBox { IsEnabled = false };
        var encryption = Group(usePassword, Row(L("ArchivePassword", "パスワード"), password));
        encryption.BorderThickness = new Thickness(0);
        var encryptionExpander = new System.Windows.Controls.Expander
        {
            Header = L("ArchiveEncryption", "暗号化"),
            Content = encryption,
            HorizontalContentAlignment = HorizontalAlignment.Stretch,
            IsEnabled = nativeAvailable
        };
        panel.Children.Add(encryptionExpander);
        if (!nativeAvailable)
        {
            var unavailable = L("ArchiveNativeOptionsUnavailable",
                "暗号化と CPU スレッド数の指定には、7-Zip の標準インストールと同じフォルダー内の項目が必要です。");
            foreach (var control in new Control[] { threads, encryptionExpander })
            {
                control.ToolTip = unavailable;
                ToolTipService.SetShowOnDisabled(control, true);
            }
        }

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
                ? Enum.GetValues<ArchiveCreation.Level>().Where(level => nativeAvailable || level != ArchiveCreation.Level.None).ToArray()
                : [ArchiveCreation.Level.None, ArchiveCreation.Level.Fast, ArchiveCreation.Level.Normal, ArchiveCreation.Level.Ultra];
            levels.ItemsSource = supported.Select(level => KeyValuePair.Create(level, levelLabels[(int)level])).ToArray();
            levels.SelectedValue = supported.Contains(selectedLevel) ? selectedLevel : ArchiveCreation.Level.Normal;
            UpdateSettings();
        }

        void UpdateSettings()
        {
            bool sevenZip = format.SelectedIndex == (int)ArchiveCreation.Format.SevenZip;
            split.IsEnabled = sevenZip;
            dictionary.IsEnabled = word.IsEnabled = sevenZip && SelectedLevel() != ArchiveCreation.Level.None;
            bool encrypted = usePassword.IsChecked == true;
            password.IsEnabled = encrypted;
            string? validation = null;
            if (!FileSystemService.IsValidNewItemName(nameBox.Text) || nameBox.Text.Length + (sevenZip && split.SelectedIndex > 0 ? 7 : 4) > 255)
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
        format.SelectionChanged += (_, _) => UpdateFormat();
        levels.SelectionChanged += (_, _) => UpdateSettings();
        split.SelectionChanged += (_, _) => UpdateSettings();
        usePassword.Checked += (_, _) => { UpdateSettings(); password.Focus(); };
        usePassword.Unchecked += (_, _) => { password.Clear(); UpdateSettings(); };
        password.PasswordChanged += (_, _) => UpdateSettings();
        dialog.Loaded += (_, _) => dialog.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, () =>
        {
            Keyboard.Focus(nameBox);
            nameBox.SelectAll();
        });
        UpdateFormat();
        if (await dialog.ShowCenteredAsync() != MessageBoxResult.Primary) return null;
        return new ArchiveCreation.Options(nameBox.Text, (ArchiveCreation.Format)format.SelectedIndex,
            SelectedLevel(), split.IsEnabled ? splitSizes[split.SelectedIndex] : 0,
            dictionary.IsEnabled ? dictionaries[dictionary.SelectedIndex] : 0,
            word.IsEnabled ? words[word.SelectedIndex] : 0, nativeAvailable ? threads.SelectedIndex : 0,
            usePassword.IsChecked == true ? password.Password : null);
    }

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
