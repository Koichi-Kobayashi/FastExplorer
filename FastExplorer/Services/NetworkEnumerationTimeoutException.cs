using FastExplorer.Models;

namespace FastExplorer.Services;

public sealed class NetworkEnumerationTimeoutException : TimeoutException
{
    public IReadOnlyList<FileSystemItem> PartialItems { get; }
    internal NetworkEnumerationTimeoutException(IReadOnlyList<FileSystemItem> partialItems)
        : base(FastExplorer.Helpers.LocalizationHelper.GetString("NetworkDiscoveryTimedOut",
            "ネットワークの検索がタイムアウトしました。最新の情報に更新して再試行してください。")) => PartialItems = partialItems;
}
