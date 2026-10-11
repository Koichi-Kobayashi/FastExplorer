using System;
using System.Collections.Concurrent;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Extensions.Logging;

namespace FastExplorer.Logging;

/// <summary>
/// 日次 + サイズ(100MB) ローテーション、保持(7日)のファイルLoggerProvider。
/// </summary>
public sealed class RollingFileLoggerProvider : ILoggerProvider
{
    private readonly RollingFileWriter _writer;
    private readonly ConcurrentDictionary<string, RollingFileLogger> _loggers = new(StringComparer.Ordinal);

    public RollingFileLoggerProvider(RollingFileLoggerOptions options)
    {
        _writer = new RollingFileWriter(options);
    }

    public ILogger CreateLogger(string categoryName)
        => _loggers.GetOrAdd(categoryName, name => new RollingFileLogger(name, _writer));

    public void Dispose()
        => _writer.Dispose();

    private sealed class RollingFileLogger(string categoryName, RollingFileWriter writer) : ILogger
    {
        private readonly string _categoryName = categoryName;
        private readonly RollingFileWriter _writer = writer;

        public IDisposable BeginScope<TState>(TState state) where TState : notnull => NullScope.Instance;

        public bool IsEnabled(LogLevel logLevel) => _writer.IsEnabled(logLevel);

        public void Log<TState>(
            LogLevel logLevel,
            EventId eventId,
            TState state,
            Exception? exception,
            Func<TState, Exception?, string> formatter)
        {
            if (!IsEnabled(logLevel))
                return;

            // 「例外が発生したとき」以外は出さない方針
            if (exception is null)
                return;

            string message;
            try
            {
                message = formatter(state, exception);
            }
            catch
            {
                try { message = state?.ToString() ?? string.Empty; }
                catch { message = "[Log message unavailable]"; }
            }

            _writer.Write(new LogEntry
            {
                TimestampUtc = DateTimeOffset.UtcNow,
                Level = logLevel,
                Category = _categoryName,
                EventId = eventId,
                Message = message,
                Exception = exception
            });
        }
    }

    private sealed class NullScope : IDisposable
    {
        public static readonly NullScope Instance = new();
        public void Dispose() { }
    }
}

public sealed class RollingFileLoggerOptions
{
    /// <summary>ログ出力先ディレクトリ（例: &lt;exe&gt;\logs）。</summary>
    public required string LogDirectoryPath { get; init; }

    /// <summary>ファイル名プレフィックス（例: app）。</summary>
    public string FilePrefix { get; init; } = "app";

    /// <summary>最小ログレベル（基本は Error）。</summary>
    public LogLevel MinimumLevel { get; init; } = LogLevel.Error;

    /// <summary>1ファイル最大サイズ（既定 100MB）。</summary>
    public long MaxFileBytes { get; init; } = 100L * 1024L * 1024L;

    /// <summary>保持日数（既定 7日）。</summary>
    public int RetentionDays { get; init; } = 7;
}

internal sealed class LogEntry
{
    public required DateTimeOffset TimestampUtc { get; init; }
    public required LogLevel Level { get; init; }
    public required string Category { get; init; }
    public required EventId EventId { get; init; }
    public required string Message { get; init; }
    public required Exception Exception { get; init; }
}

internal sealed class RollingFileWriter : IDisposable
{
    private readonly RollingFileLoggerOptions _options;
    private readonly object _gate = new();
    private readonly bool _isAvailable;

    private DateOnly _currentDateLocal;
    private int _currentIndex;
    private FileStream? _stream;
    private StreamWriter? _writer;
    private volatile bool _isDisposed;

    public RollingFileWriter(RollingFileLoggerOptions options)
    {
        _options = options;
        try
        {
            Directory.CreateDirectory(_options.LogDirectoryPath);

            _currentDateLocal = DateOnly.FromDateTime(DateTime.Now);
            _currentIndex = FindNextIndex(_currentDateLocal, startIndex: 0);
            OpenWriterFor(_currentDateLocal, _currentIndex);

            CleanupOldFiles_NoThrow();
            _isAvailable = true;
        }
        catch
        {
            // ログの初期化に失敗してもアプリを落とさない（書き込み不可パス等）
            _isAvailable = false;
            _currentDateLocal = DateOnly.FromDateTime(DateTime.Now);
            _currentIndex = 0;
            _writer = null;
            _stream = null;
        }
    }

    public bool IsEnabled(LogLevel level) => _isAvailable && !_isDisposed && level >= _options.MinimumLevel;

    public void Write(LogEntry entry)
    {
        if (!_isAvailable)
            return;

        // ログはローカル時刻で見やすく
        var tsLocal = entry.TimestampUtc.ToLocalTime();

        var sb = new StringBuilder(1024);
        sb.Append(tsLocal.ToString("yyyy-MM-dd HH:mm:ss.fff zzz", CultureInfo.InvariantCulture));
        sb.Append(" [").Append(entry.Level).Append("] ");
        sb.Append(entry.Category);
        if (entry.EventId.Id != 0 || !string.IsNullOrEmpty(entry.EventId.Name))
        {
            sb.Append(" (").Append(entry.EventId.Id);
            if (!string.IsNullOrEmpty(entry.EventId.Name))
                sb.Append(':').Append(entry.EventId.Name);
            sb.Append(')');
        }
        sb.Append(" - ").Append(entry.Message);
        sb.AppendLine();
        try { sb.AppendLine(entry.Exception.ToString()); }
        catch { sb.AppendLine(entry.Exception.GetType().FullName); }
        sb.AppendLine();

        var text = sb.ToString();

        lock (_gate)
        {
            if (_isDisposed) return;
            try
            {
                EnsureOpenAndRolledIfNeeded_NoThrow(text);
                _writer?.Write(text);
                _writer?.Flush();
                _stream?.Flush(flushToDisk: false);
            }
            catch
            {
                // 保存先の障害で元の例外処理を中断しない。次のログで再度開く。
                CloseWriter_NoThrow();
            }
        }
    }

    private void EnsureOpenAndRolledIfNeeded_NoThrow(string nextText)
    {
        try
        {
            var nowLocal = DateTime.Now;
            var today = DateOnly.FromDateTime(nowLocal);

            if (today != _currentDateLocal)
            {
                // 日次ロール
                RotateToDate(today);
                return;
            }

            if (_stream is null) OpenWriterFor(_currentDateLocal, _currentIndex);

            // サイズロール（概算：UTF-8バイト数）
            if (_stream is not null)
            {
                var nextBytes = Encoding.UTF8.GetByteCount(nextText);
                if (_stream.Length > 0 && _stream.Length + nextBytes > _options.MaxFileBytes)
                {
                    RotateToNextIndexSameDay();
                }
            }
        }
        catch
        {
            // ログ処理中の例外でアプリを落とさない
        }
    }

    private void RotateToDate(DateOnly newDateLocal)
    {
        CloseWriter_NoThrow();
        _currentDateLocal = newDateLocal;
        _currentIndex = FindNextIndex(_currentDateLocal, startIndex: 0);
        OpenWriterFor(_currentDateLocal, _currentIndex);
        CleanupOldFiles_NoThrow();
    }

    private void RotateToNextIndexSameDay()
    {
        CloseWriter_NoThrow();
        _currentIndex = FindNextIndex(_currentDateLocal, startIndex: _currentIndex + 1);
        OpenWriterFor(_currentDateLocal, _currentIndex);
        CleanupOldFiles_NoThrow();
    }

    private int FindNextIndex(DateOnly dateLocal, int startIndex)
    {
        for (int i = startIndex; i < 10_000; i++)
        {
            var path = BuildLogFilePath(dateLocal, i);
            if (!File.Exists(path))
                return i;

            // 既存ファイルが閾値未満なら、追記して継続利用（同日同インデックス）
            try
            {
                var fi = new FileInfo(path);
                if (fi.Length < _options.MaxFileBytes)
                    return i;
            }
            catch
            {
                // 読めない場合は次へ
            }
        }

        // ここまで来るのは異常だが、0にフォールバック
        return startIndex;
    }

    private string BuildLogFilePath(DateOnly dateLocal, int index)
    {
        var date = dateLocal.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        var suffix = index == 0 ? string.Empty : $"_{index:000}";
        var fileName = $"{_options.FilePrefix}-{date}{suffix}.log";
        return Path.Combine(_options.LogDirectoryPath, fileName);
    }

    private void OpenWriterFor(DateOnly dateLocal, int index)
    {
        var path = BuildLogFilePath(dateLocal, index);
        Directory.CreateDirectory(_options.LogDirectoryPath);

        _stream = new FileStream(
            path,
            FileMode.Append,
            FileAccess.Write,
            FileShare.ReadWrite,
            bufferSize: 64 * 1024,
            useAsync: false);

        _writer = new StreamWriter(_stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false))
        {
            AutoFlush = true
        };
    }

    private void CloseWriter_NoThrow()
    {
        try { _writer?.Dispose(); } catch { }
        try { _stream?.Dispose(); } catch { }
        _writer = null;
        _stream = null;
    }

    private void CleanupOldFiles_NoThrow()
    {
        try
        {
            var dir = _options.LogDirectoryPath;
            if (!Directory.Exists(dir))
                return;

            var cutoff = DateTime.Now.Date.AddDays(-_options.RetentionDays);
            foreach (var file in Directory.EnumerateFiles(dir, $"{_options.FilePrefix}-*.log", SearchOption.TopDirectoryOnly))
            {
                try
                {
                    var info = new FileInfo(file);
                    var dt = info.LastWriteTime.Date;
                    if (dt < cutoff)
                    {
                        info.Delete();
                    }
                }
                catch
                {
                    // 削除できないものは無視（ロック等）
                }
            }
        }
        catch
        {
            // 無視
        }
    }

    public void Dispose()
    {
        lock (_gate)
        {
            _isDisposed = true;
            CloseWriter_NoThrow();
        }
    }
}

