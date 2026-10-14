using System;

namespace FastExplorer.Services
{
    /// <summary>
    /// パスへのタグ付与（tag_assignments）の変更をアプリ内へ通知します。
    /// </summary>
    public static class TagAssignmentsChangeNotifier
    {
        public static event EventHandler? TagAssignmentsChanged;

        public static void NotifyTagAssignmentsChanged(IEnumerable<string>? keys = null, IEnumerable<string>? paths = null)
        {
            TagAssignmentsChanged?.Invoke(null, new TagChangeEventArgs(keys, paths));
        }
    }
}

