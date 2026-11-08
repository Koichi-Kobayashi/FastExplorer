using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace FastExplorer.Helpers
{
    /// <summary>
    /// 多言語化を管理するヘルパークラス
    /// </summary>
    public static class LocalizationHelper
    {
        private static Dictionary<string, string>? _currentLanguage;
        private static string _currentLanguageCode = "ja-JP";
        private static readonly object _loadLock = new object();
        private static readonly string[] SupportedLanguages = ["ja-JP", "en-US", "zh-Hans", "es-ES", "de-DE", "fr-FR", "ko-KR", "hi-IN"];

        /// <summary>
        /// 言語が変更されたときに発火するイベント
        /// </summary>
        public static event EventHandler<string>? LanguageChanged;

        /// <summary>
        /// 現在の言語コードを取得または設定します
        /// </summary>
        public static string CurrentLanguageCode
        {
            get => _currentLanguageCode;
            set
            {
                value = NormalizeLanguageCode(value);
                if (_currentLanguageCode != value)
                {
                    LoadLanguage(value);
                    // 言語変更イベントを発火
                    LanguageChanged?.Invoke(null, value);
                }
            }
        }

        /// <summary>
        /// 起動時用：言語コードのみ設定し、.resw の読み込みは行いません。
        /// ウィンドウ表示後に EnsureLanguageLoaded() を呼ぶか、初回 GetString 時に自動で読み込みます。
        /// </summary>
        /// <param name="languageCode">言語コード（例: "ja-JP", "zh-Hans"）</param>
        public static void SetLanguageCodeForStartup(string languageCode)
        {
            lock (_loadLock)
            {
                _currentLanguageCode = NormalizeLanguageCode(languageCode);
                _currentLanguage = null;
            }
        }

        public static string NormalizeLanguageCode(string? languageCode) =>
            (languageCode ?? string.Empty).Split('-')[0].ToLowerInvariant() switch
            {
                "ja" => "ja-JP", "en" => "en-US", "es" => "es-ES",
                "de" => "de-DE", "fr" => "fr-FR", "ko" => "ko-KR",
                "hi" => "hi-IN", "zh" => "zh-Hans", _ => "en-US"
            };

        /// <summary>
        /// 言語リソース（.resw）が未読み込みの場合に読み込みます。ウィンドウ表示後にバックグラウンドで呼ぶと起動が軽くなります。
        /// </summary>
        public static void EnsureLanguageLoaded()
        {
            if (_currentLanguage == null)
            {
                LoadLanguage(_currentLanguageCode);
            }
        }

        /// <summary>
        /// 言語ファイルを読み込みます
        /// </summary>
        /// <param name="languageCode">言語コード（例: "ja-JP", "en-US"）</param>
        public static void LoadLanguage(string languageCode)
        {
            languageCode = NormalizeLanguageCode(languageCode);
            lock (_loadLock)
            {
                if (_currentLanguage != null && _currentLanguageCode == languageCode)
                    return;

                Dictionary<string, string>? loaded = null;
                foreach (var code in new[] { languageCode, "en-US" }.Distinct())
                {
                    try
                    {
                        var path = GetLanguageResourcePath(code);
                        if (File.Exists(path)) loaded = LoadFromReswFile(path);
                        if (loaded is { Count: > 0 }) break;
                    }
                    catch
                    {
                        loaded = null;
                    }
                }

                _currentLanguageCode = languageCode;
                _currentLanguage = loaded;
            }
        }

        internal static Dictionary<string, HashSet<string>> GetTranslations(IEnumerable<string> keys)
        {
            var translations = keys.ToDictionary(key => key, _ => new HashSet<string>(StringComparer.Ordinal));
            foreach (var code in SupportedLanguages)
            {
                var language = LoadFromReswFile(GetLanguageResourcePath(code));
                if (language == null) continue;
                foreach (var (key, values) in translations)
                {
                    if (language.TryGetValue(key, out var value)) values.Add(value);
                }
            }
            return translations;
        }

        private static string GetLanguageResourcePath(string code)
        {
            var directory = Path.GetDirectoryName(typeof(LocalizationHelper).Assembly.Location);
            if (string.IsNullOrEmpty(directory)) directory = AppDomain.CurrentDomain.BaseDirectory;
            return Path.Combine(directory, "Strings", code, "Resources.resw");
        }

        /// <summary>
        /// .reswファイルからリソースを読み込みます
        /// </summary>
        /// <param name="reswFilePath">.reswファイルのパス</param>
        /// <returns>リソースの辞書</returns>
        private static Dictionary<string, string>? LoadFromReswFile(string reswFilePath)
        {
            try
            {
                var result = new Dictionary<string, string>();
                var doc = XDocument.Load(reswFilePath);
                var root = doc.Root;
                if (root == null)
                {
                    return null;
                }

                // XNamespaceを定義
                XNamespace ns = "";

                // data要素を取得
                var dataElements = root.Elements(ns + "data");
                
                foreach (var dataElement in dataElements)
                {
                    var nameAttribute = dataElement.Attribute("name");
                    if (nameAttribute == null)
                    {
                        continue;
                    }

                    var key = nameAttribute.Value;
                    var valueElement = dataElement.Element(ns + "value");
                    if (valueElement != null)
                    {
                        // XDocument already decodes XML entities exactly once.
                        result[key] = valueElement.Value;
                    }
                }

                return result;
            }
            catch (Exception)
            {
                // ログ出力は不要
                return null;
            }
        }

        /// <summary>
        /// 指定されたキーの翻訳文字列を取得します
        /// </summary>
        /// <param name="key">翻訳キー</param>
        /// <param name="defaultValue">デフォルト値（キーが見つからない場合）</param>
        /// <returns>翻訳された文字列</returns>
        public static string GetString(string key, string? defaultValue = null)
        {
            // 高速化：nullチェックを削減（_currentLanguageはnullの可能性が低い）
            var language = _currentLanguage;
            if (language == null)
            {
                LoadLanguage(_currentLanguageCode);
                language = _currentLanguage;
            }

            // 高速化：TryGetValueを直接使用（nullチェックを削減）
            if (language != null && language.TryGetValue(key, out var value))
            {
                return value;
            }

            return defaultValue ?? key;
        }

        /// <summary>
        /// 指定されたキーの翻訳文字列を取得します（フォーマット文字列対応）
        /// </summary>
        /// <param name="key">翻訳キー</param>
        /// <param name="args">フォーマット引数</param>
        /// <returns>翻訳された文字列</returns>
        public static string GetString(string key, params object[] args)
        {
            var format = GetString(key);
            try
            {
                return string.Format(format, args);
            }
            catch
            {
                return format;
            }
        }

        /// <summary>翻訳がない場合の書式を指定し、値を埋め込んだ文字列を取得します。</summary>
        public static string GetString(string key, string defaultValue, params object[] args)
        {
            var format = GetString(key, defaultValue);
            try { return string.Format(format, args); }
            catch (FormatException) { return format; }
        }

        /// <summary>
        /// システムの言語コードを取得して言語を初期化します
        /// </summary>
        public static void InitializeFromSystemLanguage()
        {
            var culture = CultureInfo.CurrentUICulture;
            var cultureName = culture.Name; // 例: "ja-JP", "en-US"
            
            // 完全一致を試す
            if (SupportedLanguages.Contains(cultureName))
            {
                CurrentLanguageCode = cultureName;
            }
            else
            {
                // 言語コードのみで一致するものを探す
                var languageCode = culture.TwoLetterISOLanguageName.ToLowerInvariant();
                var matchedLanguage = languageCode switch
                {
                    "ja" => "ja-JP",
                    "en" => "en-US",
                    "zh" => "zh-Hans",
                    "es" => "es-ES",
                    "de" => "de-DE",
                    "fr" => "fr-FR",
                    "ko" => "ko-KR",
                    "hi" => "hi-IN",
                    _ => "en-US" // デフォルトは英語
                };
                CurrentLanguageCode = matchedLanguage;
            }
        }

        /// <summary>
        /// 初期化（アプリケーション起動時に呼び出す）
        /// 静的コンストラクタでは初期化しない（設定から読み込むため）
        /// </summary>
        static LocalizationHelper()
        {
            // 静的コンストラクタでは初期化しない
            // App.xaml.csのOnStartupで設定から読み込む
        }
    }
}

