using FastExplorer.Helpers;

namespace FastExplorer.Models;

public sealed record ContextCommandDefinition(string Id, string ResourceKey, string FallbackLabel)
{
    public string Label => LocalizationHelper.GetString(ResourceKey, FallbackLabel);
}

/// <summary>Stable IDs shared by saved favorites and the settings picker.</summary>
public static class ContextCommandCatalog
{
    public static IReadOnlyList<ContextCommandDefinition> BuiltInCommands { get; } = Array.AsReadOnly(new[]
    {
        new ContextCommandDefinition("BuiltIn.Open", "Open", "開く"),
        new ContextCommandDefinition("BuiltIn.OpenWith", "OpenWith", "アプリを指定して開く"),
        new ContextCommandDefinition("BuiltIn.OpenInNewTab", "OpenInNewTab", "新しいタブで開く"),
        new ContextCommandDefinition("BuiltIn.OpenInNewWindow", "OpenInNewWindow", "新しいウィンドウで開く"),
        new ContextCommandDefinition("BuiltIn.Cut", "Cut", "切り取り"),
        new ContextCommandDefinition("BuiltIn.Copy", "Copy", "コピー"),
        new ContextCommandDefinition("BuiltIn.CopyPath", "CopyFullPath", "パスをコピー"),
        new ContextCommandDefinition("BuiltIn.Rename", "Rename", "名前の変更"),
        new ContextCommandDefinition("BuiltIn.Tag", "Tags", "タグ"),
        new ContextCommandDefinition("BuiltIn.Compress", "Compress", "圧縮"),
        new ContextCommandDefinition("BuiltIn.Extract", "ExtractHere", "ここに展開"),
        new ContextCommandDefinition("BuiltIn.Delete", "Delete", "削除"),
        new ContextCommandDefinition("BuiltIn.Properties", "Properties", "プロパティ"),
        new ContextCommandDefinition("BuiltIn.Refresh", "Refresh", "最新の情報に更新"),
        new ContextCommandDefinition("BuiltIn.Paste", "Paste", "貼り付け"),
        new ContextCommandDefinition("BuiltIn.PasteShortcut", "PasteShortcut", "ショートカットを貼り付け"),
        new ContextCommandDefinition("BuiltIn.OpenTerminal", "OpenTerminal", "ターミナルで開く"),
        new ContextCommandDefinition("BuiltIn.PinToSidebar", "PinToSidebar", "サイドバーにピン留め"),
        new ContextCommandDefinition("BuiltIn.PinToStart", "PinToStart", "スタートメニューにショートカットを作る")
    });

    public static string GetLabel(string id) => BuiltInCommands.FirstOrDefault(command => command.Id == id)?.Label
        ?? LocalizationHelper.GetString("ContextCommandUnavailable", "利用できない操作");
}
