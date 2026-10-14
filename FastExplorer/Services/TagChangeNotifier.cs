using System;

namespace FastExplorer.Services
{
    /// <summary>
    /// タグキー（tag_keys）の作成/更新/削除をアプリ内へ通知します。
    /// </summary>
    public static class TagChangeNotifier
    {
        public static event EventHandler? TagsChanged;

        public static void NotifyTagsChanged(IEnumerable<string>? keys = null)
        {
            TagsChanged?.Invoke(null, new TagChangeEventArgs(keys));
        }
    }
}

