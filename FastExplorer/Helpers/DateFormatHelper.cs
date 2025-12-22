using System;
using FastExplorer.Helpers;
using FastExplorer.Services;

namespace FastExplorer.Helpers
{
    /// <summary>
    /// 日付形式のヘルパークラス
    /// </summary>
    public static class DateFormatHelper
    {
        private static DateFormatType _currentDateFormat = DateFormatType.App;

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
            // App形式の場合のみ相対時間の計算が必要
            if (formatType == DateFormatType.App)
            {
                var now = DateTime.Now;
                var timeSpan = now - dateTime;
                return FormatAppDate(dateTime, timeSpan, now);
            }

            // System/Universal形式の場合は直接フォーマット（DateTime.Nowの取得を回避）
            return formatType switch
            {
                DateFormatType.System => dateTime.ToString("yyyy/MM/dd HH:mm"),
                DateFormatType.Universal => dateTime.ToString("yyyy-MM-dd HH:mm:ss"),
                _ => dateTime.ToString("yyyy/MM/dd HH:mm")
            };
        }

        /// <summary>
        /// アプリ形式で日付をフォーマットします（相対時間と多言語対応形式）
        /// </summary>
        private static string FormatAppDate(DateTime dateTime, TimeSpan timeSpan, DateTime now)
        {
            // 今日の日付かどうかを確認
            var isToday = dateTime.Date == now.Date;
            
            // 相対時間を表示（1分未満の場合）
            if (timeSpan.TotalSeconds < 60 && timeSpan.TotalSeconds >= 0)
            {
                var seconds = (int)timeSpan.TotalSeconds;
                return LocalizationHelper.GetString("SecondsAgo", "{0}秒前", seconds);
            }
            
            // 1時間未満の場合
            if (timeSpan.TotalMinutes < 60 && timeSpan.TotalMinutes >= 0)
            {
                var minutes = (int)timeSpan.TotalMinutes;
                return LocalizationHelper.GetString("MinutesAgo", "{0}分前", minutes);
            }
            
            // 今日の場合、時刻のみ表示
            if (isToday)
            {
                return dateTime.ToString("HH:mm");
            }
            
            // それ以外の場合は多言語対応形式で表示
            var year = LocalizationHelper.GetString("DateFormatYear", "年");
            var month = LocalizationHelper.GetString("DateFormatMonth", "月");
            var day = LocalizationHelper.GetString("DateFormatDay", "日");
            
            // 英語の場合は異なる形式を使用
            if (string.IsNullOrEmpty(year) && string.IsNullOrEmpty(month) && string.IsNullOrEmpty(day))
            {
                // 英語形式: yyyy/MM/dd
                return dateTime.ToString("yyyy/MM/dd");
            }
            else
            {
                // 日本語・中国語形式: yyyy年MM月dd日
                return $"{dateTime:yyyy}{year}{dateTime:MM}{month}{dateTime:dd}{day}";
            }
        }
    }
}
