using System.Globalization;
using System.Windows.Data;
using FastExplorer.Helpers;

namespace FastExplorer.Views.Pages.SettingsPage;

public sealed class ContextCommandLabelConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
    {
        var id = value as string ?? "";
        var (key, fallback) = id switch
        {
            "BuiltIn.Open" => ("Open", "開く"),
            "BuiltIn.OpenWith" => ("OpenWith", "アプリを指定して開く"),
            "BuiltIn.Copy" => ("Copy", "コピー"),
            "BuiltIn.Cut" => ("Cut", "切り取り"),
            "BuiltIn.CopyPath" => ("CopyFullPath", "パスをコピー"),
            "BuiltIn.Rename" => ("Rename", "名前の変更"),
            "BuiltIn.Delete" => ("Delete", "削除"),
            "BuiltIn.Properties" => ("Properties", "プロパティ"),
            "BuiltIn.OpenTerminal" => ("OpenTerminal", "ターミナルで開く"),
            "BuiltIn.OpenInNewTab" => ("OpenInNewTab", "新しいタブで開く"),
            "BuiltIn.OpenInNewWindow" => ("OpenInNewWindow", "新しいウィンドウで開く"),
            "BuiltIn.Tag" => ("Tags", "タグ"),
            "BuiltIn.Compress" => ("Compress", "圧縮"),
            "BuiltIn.Extract" => ("ExtractHere", "ここに展開"),
            "BuiltIn.Refresh" => ("Refresh", "最新の情報に更新"),
            "BuiltIn.Paste" => ("Paste", "貼り付け"),
            "BuiltIn.PasteShortcut" => ("PasteShortcut", "ショートカットを貼り付け"),
            "BuiltIn.PinToSidebar" => ("PinToSidebar", "サイドバーにピン留め"),
            "BuiltIn.PinToStart" => ("PinToStart", "スタートメニューにショートカットを作る"),
            _ => ("ContextCommandUnavailable", "利用できない操作")
        };
        return LocalizationHelper.GetString(key, fallback);
    }
    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => throw new NotSupportedException();
}
