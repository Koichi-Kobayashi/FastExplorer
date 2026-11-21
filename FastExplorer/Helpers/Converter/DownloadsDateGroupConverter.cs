using System.Globalization;
using System.Windows.Data;
using FastExplorer.Models;

namespace FastExplorer.Helpers.Converter;

internal sealed class DownloadsDateGroupConverter : IValueConverter
{
    // The enum order keeps groups newest first, independent of the row sort.
    internal enum DateGroup
    {
        Future, Today, Yesterday, ThisWeek, LastWeek, ThisMonth, LastMonth, ThisYear, Older
    }

    internal sealed class GroupName(DateGroup dateGroup, string label) : ObservableObject
    {
        private bool _isExpanded = true;

        public DateGroup DateGroup { get; } = dateGroup;

        public bool IsExpanded
        {
            get => _isExpanded;
            set => SetProperty(ref _isExpanded, value);
        }

        public override string ToString() => label;
    }

    private readonly DayOfWeek _firstDayOfWeek =
        CultureInfo.GetCultureInfo(LocalizationHelper.CurrentLanguageCode).DateTimeFormat.FirstDayOfWeek;

    private readonly GroupName[] _groupNames =
    [
        new(DateGroup.Future, LocalizationHelper.GetString("FutureDateGroup")),
        new(DateGroup.Today, LocalizationHelper.GetString("Today")),
        new(DateGroup.Yesterday, LocalizationHelper.GetString("Yesterday")),
        new(DateGroup.ThisWeek, LocalizationHelper.GetString("DownloadsThisWeek")),
        new(DateGroup.LastWeek, LocalizationHelper.GetString("DownloadsLastWeek")),
        new(DateGroup.ThisMonth, LocalizationHelper.GetString("DownloadsThisMonth")),
        new(DateGroup.LastMonth, LocalizationHelper.GetString("DownloadsLastMonth")),
        new(DateGroup.ThisYear, LocalizationHelper.GetString("DownloadsThisYear")),
        new(DateGroup.Older, LocalizationHelper.GetString("DownloadsOlder"))
    ];

    internal static PropertyGroupDescription CreateGroupDescription() =>
        new(nameof(FileSystemItem.LastModified), new DownloadsDateGroupConverter())
        {
            CustomSort = Comparer<CollectionViewGroup>.Create((left, right) =>
                ((GroupName)left!.Name).DateGroup.CompareTo(((GroupName)right!.Name).DateGroup))
        };

    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
    {
        var today = DateTime.Today;
        var modified = (DateTime)value;
        var date = (modified.Kind == DateTimeKind.Utc ? modified.ToLocalTime() : modified).Date;
        return _groupNames[(int)GetDateGroup(date, today, _firstDayOfWeek)];
    }

    internal static DateGroup GetDateGroup(DateTime date, DateTime today, DayOfWeek firstDayOfWeek)
    {
        var daysSinceWeekStart = (7 + (int)today.DayOfWeek - (int)firstDayOfWeek) % 7;
        var thisWeek = today.AddDays(-daysSinceWeekStart);
        var thisMonth = new DateTime(today.Year, today.Month, 1);

        if (date > today) return DateGroup.Future;
        if (date == today) return DateGroup.Today;
        if (date == today.AddDays(-1)) return DateGroup.Yesterday;
        if (date >= thisWeek) return DateGroup.ThisWeek;
        if (date >= thisWeek.AddDays(-7)) return DateGroup.LastWeek;
        if (date >= thisMonth) return DateGroup.ThisMonth;
        if (date >= thisMonth.AddMonths(-1)) return DateGroup.LastMonth;
        if (date.Year == today.Year) return DateGroup.ThisYear;
        return DateGroup.Older;
    }

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
        throw new NotSupportedException();
}
