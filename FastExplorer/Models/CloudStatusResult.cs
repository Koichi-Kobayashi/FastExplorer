namespace FastExplorer.Models;

public enum CloudItemState
{
    Unknown = -1, None = 0, OnlineOnly = 1, AvailableLocally = 2, AlwaysAvailable = 3,
    PendingUpload = 4, PendingDownload = 5, Syncing = 6, SyncError = 7,
    Warning = 8, Excluded = 9, Pending = 10
}

public enum CloudStatusOutcome { Success, NotProvided, Failed, UnknownValue, Conflicting }

public enum CloudPresentationOutcome { Success, NotProvided, Unsupported, Failed }
public sealed record CloudStatusBadge(string ImageReference, string? DisplayValue = null);

/// <summary>Ordered provider presentation, independent of synchronization/ sharing semantics.</summary>
public sealed record CloudStatusPresentation(CloudPresentationOutcome Outcome,
    IReadOnlyList<CloudStatusBadge> Badges, int? HResult = null,
    string Source = "IShellItem2/UIStatus/validated property stores");

/// <summary>Facts only: local availability/pinning never implies transfer activity.</summary>
public sealed record CloudFileFacts(uint PlaceholderState, uint Attributes, uint ReparseTag,
    int? PinState = null, int? InSyncState = null, long? OnDiskBytes = null, int? HResult = null);

public sealed record CloudStatusResult(string Path, CloudItemState State, CloudStatusOutcome Outcome,
    uint? RawState, ushort? NativeType, string Source, int? HResult, DateTimeOffset RetrievedAt,
    long Generation = 0, CloudFileFacts? Facts = null, CloudStatusPresentation? Presentation = null)
{
    public string TooltipKey => Outcome == CloudStatusOutcome.Failed ? "CloudStatusUnavailable" :
        State == CloudItemState.Unknown ? "CloudStatusUnknown" : "CloudStatus" + State;

    public static CloudStatusResult FromShell(string path, int hr, ushort type, uint raw, CloudFileFacts? facts = null)
    {
        var outcome = hr < 0 ? CloudStatusOutcome.Failed : type is 0 or 1 ? CloudStatusOutcome.NotProvided :
            type != 19 || raw > 10 ? CloudStatusOutcome.UnknownValue : CloudStatusOutcome.Success;
        var state = outcome == CloudStatusOutcome.Success ? (CloudItemState)raw : CloudItemState.Unknown;
        // Only flag actual contradictions; CFAPI never turns an unknown Shell state into a green check.
        if (outcome == CloudStatusOutcome.Success && facts is { } f &&
            ((state == CloudItemState.AlwaysAvailable && f.PinState is not null and not 1) ||
             (state is CloudItemState.AvailableLocally or CloudItemState.AlwaysAvailable && f.InSyncState == 0)))
        { outcome = CloudStatusOutcome.Conflicting; state = CloudItemState.Unknown; }
        return new(path, state, outcome, type == 19 ? raw : null, type, "IShellItem2.GetProperty", hr,
            DateTimeOffset.UtcNow, Facts: facts);
    }
}
