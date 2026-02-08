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
                if (_currentLanguageCode != value)
                {
                    _currentLanguageCode = value;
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
            _currentLanguageCode = languageCode;
            // _currentLanguage は null のまま。EnsureLanguageLoaded() または初回 GetString で読み込む
        }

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
            lock (_loadLock)
            {
                // 既に同じ言語で読み込み済みならスキップ（マルチスレッド時の二重読み込み防止）
                if (_currentLanguage != null && _currentLanguageCode == languageCode)
                {
                    return;
                }

                _currentLanguageCode = languageCode;
            }

            try
            {
                var assemblyLocation = System.Reflection.Assembly.GetExecutingAssembly().Location;
                var assemblyDirectory = Path.GetDirectoryName(assemblyLocation);
                if (string.IsNullOrEmpty(assemblyDirectory))
                {
                    assemblyDirectory = AppDomain.CurrentDomain.BaseDirectory;
                }

                Dictionary<string, string>? loaded = null;

                // まず指定された言語の.reswファイルを試す
                var reswFilePath = Path.Combine(assemblyDirectory, "Strings", languageCode, "Resources.resw");
                if (File.Exists(reswFilePath))
                {
                    loaded = LoadFromReswFile(reswFilePath);
                    if (loaded != null && loaded.Count > 0)
                    {
                        lock (_loadLock) { _currentLanguage = loaded; }
                        return;
                    }
                }

                // .reswファイルが見つからない、または読み込みに失敗した場合は英語を試す
                if (languageCode != "en-US")
                {
                    var englishReswFilePath = Path.Combine(assemblyDirectory, "Strings", "en-US", "Resources.resw");
                    if (File.Exists(englishReswFilePath))
                    {
                        loaded = LoadFromReswFile(englishReswFilePath);
                        if (loaded != null && loaded.Count > 0)
                        {
                            lock (_loadLock) { _currentLanguage = loaded; }
                            return;
                        }
                    }
                }

                lock (_loadLock)
                {
                    _currentLanguage = null;
                }
            }
            catch (Exception)
            {
                if (languageCode != "en-US")
                {
                    try
                    {
                        var assemblyLocation = System.Reflection.Assembly.GetExecutingAssembly().Location;
                        var assemblyDirectory = Path.GetDirectoryName(assemblyLocation);
                        if (string.IsNullOrEmpty(assemblyDirectory))
                        {
                            assemblyDirectory = AppDomain.CurrentDomain.BaseDirectory;
                        }
                        var englishReswFilePath = Path.Combine(assemblyDirectory, "Strings", "en-US", "Resources.resw");
                        if (File.Exists(englishReswFilePath))
                        {
                            var loaded = LoadFromReswFile(englishReswFilePath);
                            lock (_loadLock) { _currentLanguage = loaded; }
                        }
                    }
                    catch
                    {
                        lock (_loadLock) { _currentLanguage = null; }
                    }
                }
                else
                {
                    lock (_loadLock) { _currentLanguage = null; }
                }
            }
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
                        var value = valueElement.Value;
                        // XMLエスケープを解除
                        value = UnescapeXml(value);
                        result[key] = value;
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
        /// XMLエスケープを解除します
        /// </summary>
        /// <param name="text">エスケープされたテキスト</param>
        /// <returns>エスケープ解除されたテキスト</returns>
        private static string UnescapeXml(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }

            // XMLエンティティをデコード
            text = text.Replace("&amp;", "&");
            text = text.Replace("&lt;", "<");
            text = text.Replace("&gt;", ">");
            text = text.Replace("&quot;", "\"");
            text = text.Replace("&apos;", "'");
            // XMLの改行エンティティを実際の改行に変換
            text = text.Replace("&#xA;", "\n");
            text = text.Replace("&#xD;", "\r");
            
            return text;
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

        /// <summary>
        /// システムの言語コードを取得して言語を初期化します
        /// </summary>
        public static void InitializeFromSystemLanguage()
        {
            var culture = CultureInfo.CurrentUICulture;
            var cultureName = culture.Name; // 例: "ja-JP", "en-US"
            
            // サポートされている言語のみを読み込む
            var supportedLanguages = new[] { "ja-JP", "en-US", "zh-Hans", "es-ES", "de-DE", "fr-FR", "ko-KR", "hi-IN" };
            
            // 完全一致を試す
            if (supportedLanguages.Contains(cultureName))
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

