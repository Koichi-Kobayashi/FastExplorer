using System;
using FastExplorer.Helpers;
using FastExplorer.Services;
using System.Globalization;

namespace FastExplorer.Helpers
{
    /// <summary>
    /// 日付形式のヘルパークラス
    /// </summary>
    public static class DateFormatHelper
    {
        private static DateFormatType _currentDateFormat = DateFormatType.App;
        
        // キャッシュ用フィールド（ListView表示の高速化：LocalizationHelper.GetString()の呼び出しを削減）
        private static string? _cachedYear;
        private static string? _cachedMonth;
        private static string? _cachedDay;
        private static string? _cachedLanguageCode;

        /// <summary>
        /// 現在の日付形式を取得または設定します
        /// </summary>
        public static DateFormatType CurrentDateFormat
        {
            get => _currentDateFormat;
            set
            {
                if (_currentDateFormat != value)
                {
                    _currentDateFormat = value;
                    DateFormatChanged?.Invoke();
                }
            }
        }

        /// <summary>
        /// 日付形式が変更されたときに発生するイベント
        /// </summary>
        public static event Action? DateFormatChanged;

        // キャッシュ用フィールド（ListView表示の高速化：DateTime.Nowの取得を削減）
        private static DateTime _cachedNow = DateTime.MinValue;
        private static readonly object _nowLock = new object();
        private const int NowCacheMilliseconds = 1000; // 1秒間キャッシュ

        /// <summary>
        /// 現在時刻を取得します（キャッシュを使用してパフォーマンスを向上）
        /// </summary>
        private static DateTime GetCachedNow()
        {
            var now = DateTime.Now;
            lock (_nowLock)
            {
                // 1秒以内の場合はキャッシュを使用（ListView表示の高速化）
                var age = (now - _cachedNow).TotalMilliseconds;
                if (age >= 0 && age < NowCacheMilliseconds)
                {
                    return _cachedNow;
                }
                _cachedNow = now;
                return now;
            }
        }

        /// <summary>
        /// 指定された日時を現在の日付形式に基づいてフォーマットします
        /// </summary>
        /// <param name="dateTime">フォーマットする日時</param>
        /// <returns>フォーマット済みの日時文字列</returns>
        public static string FormatDate(DateTime dateTime)
        {
            return FormatDate(dateTime, _currentDateFormat);
        }

        /// <summary>
        /// 指定された日時を指定された日付形式でフォーマットします
        /// </summary>
        /// <param name="dateTime">フォーマットする日時</param>
        /// <param name="formatType">日付形式</param>
        /// <returns>フォーマット済みの日時文字列</returns>
        public static string FormatDate(DateTime dateTime, DateFormatType formatType)
        {
            if (dateTime.Kind == DateTimeKind.Utc) dateTime = dateTime.ToLocalTime();
            // App形式の場合のみ相対時間の計算が必要
            if (formatType == DateFormatType.App)
            {
                var now = GetCachedNow(); // キャッシュを使用（ListView表示の高速化）
                return FormatAppDate(dateTime, now);
            }

            // System/Universal形式の場合は直接フォーマット（DateTime.Nowの取得を回避）
            return formatType switch
            {
                DateFormatType.System => dateTime.ToString("yyyy/MM/dd HH:mm"),
                DateFormatType.Universal => dateTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
                _ => dateTime.ToString("yyyy/MM/dd HH:mm")
            };
        }

        /// <summary>
        /// アプリ形式で日付をフォーマットします（相対時間と多言語対応形式）
        /// </summary>
        internal static string FormatAppDate(DateTime dateTime, DateTime now)
        {
            var timeSpan = now - dateTime;
            
            // 相対時間を表示（1分未満の場合）
            if (timeSpan.TotalSeconds < 60 && timeSpan.TotalSeconds >= 0)
            {
                var seconds = (int)timeSpan.TotalSeconds;
                return LocalizationHelper.GetString("SecondsAgo", new object[] { seconds });
            }
            
            // 1時間未満の場合
            if (timeSpan.TotalMinutes < 60 && timeSpan.TotalMinutes >= 0)
            {
                var minutes = (int)timeSpan.TotalMinutes;
                return LocalizationHelper.GetString("MinutesAgo", new object[] { minutes });
            }
            
            var culture = CultureInfo.CurrentCulture;
            // 今日の場合、時刻のみ表示
            if (dateTime.Date == now.Date)
            {
                return dateTime.ToString("t", culture);
            }
            
            // それ以外の場合は多言語対応形式で表示（キャッシュを使用して高速化）
            var currentLanguageCode = LocalizationHelper.CurrentLanguageCode;
            if (_cachedLanguageCode != currentLanguageCode)
            {
                // 言語が変更された場合はキャッシュを更新
                _cachedYear = LocalizationHelper.GetString("DateFormatYear", "年");
                _cachedMonth = LocalizationHelper.GetString("DateFormatMonth", "月");
                _cachedDay = LocalizationHelper.GetString("DateFormatDay", "日");
                _cachedLanguageCode = currentLanguageCode;
            }
            
            var year = _cachedYear ?? "年";
            var month = _cachedMonth ?? "月";
            var day = _cachedDay ?? "日";
            
            // 短い時刻をバッファに書き込み、通常は最終結果の文字列だけを生成する。
            Span<char> timeBuffer = stackalloc char[64];
            ReadOnlySpan<char> time = dateTime.TryFormat(timeBuffer, out int written, "t", culture)
                ? timeBuffer[..written]
                : dateTime.ToString("t", culture).AsSpan();

            if (string.IsNullOrEmpty(year) && string.IsNullOrEmpty(month) && string.IsNullOrEmpty(day))
            {
                return string.Create(CultureInfo.InvariantCulture, $"{dateTime:yyyy/MM/dd} {time}");
            }

            return string.Create(CultureInfo.InvariantCulture, $"{dateTime:yyyy}{year}{dateTime:MM}{month}{dateTime:dd}{day} {time}");
        }
    }
}
