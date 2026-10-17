namespace FastExplorer.Models;

public sealed record DetailsColumnSetting
{
    public string Id { get; init; } = "";
    public bool IsVisible { get; init; } = true;
    public double Width { get; init; }
    public int DisplayIndex { get; init; }

    public static List<DetailsColumnSetting> Defaults() => new[]
    {
        ("Name", 350d), ("CloudStatus", 56d), ("FullPath", 420d), ("OriginalPath", 420d), ("DeletedDate", 160d),
        ("Size", 100d), ("Extension", 90d), ("LastModified", 200d), ("TagsText", 150d)
    }.Select((column, index) => new DetailsColumnSetting { Id = column.Item1, Width = column.Item2, DisplayIndex = index }).ToList();

    public static List<DetailsColumnSetting> Normalize(IEnumerable<DetailsColumnSetting>? source)
    {
        var incoming = (source ?? []).Where(column => column != null && !string.IsNullOrWhiteSpace(column.Id)).GroupBy(column => column.Id)
            .ToDictionary(group => group.Key, group => group.First());
        var columns = Defaults().Select(defaults =>
        {
            if (!incoming.TryGetValue(defaults.Id, out var saved)) return defaults;
            return saved with
            {
                IsVisible = defaults.Id == "Name" || saved.IsVisible,
                Width = double.IsFinite(saved.Width) && saved.Width > 0 ? Math.Clamp(saved.Width, 1, 10000) : defaults.Width,
                DisplayIndex = Math.Max(0, saved.DisplayIndex)
            };
        }).OrderBy(column => column.Id == "Name" ? -1 : column.DisplayIndex).ToList();
        // Insert a new column without reordering the user's existing columns or duplicating indices.
        if (!incoming.ContainsKey("CloudStatus"))
        {
            var cloud = columns.Single(column => column.Id == "CloudStatus");
            columns.Remove(cloud); columns.Insert(1, cloud);
        }
        return columns.Select((column, index) => column with { DisplayIndex = index }).ToList();
    }
}
