using System.Reflection;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Helpers;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

internal static partial class Program
{
    private static void CheckMessageBoxTitles()
    {
        var resolve = typeof(FastExplorer.App).Assembly.GetType("FastExplorer.Helpers.MessageBoxPresentation")!
            .GetMethod("ResolveTitle", BindingFlags.Static | BindingFlags.NonPublic)!;
        string Resolve(string? title) => (string)resolve.Invoke(null, [title])!;
        var languageField = typeof(LocalizationHelper).GetField("_currentLanguage", BindingFlags.Static | BindingFlags.NonPublic)!;
        string originalLanguage = LocalizationHelper.CurrentLanguageCode;
        try
        {
            foreach (var language in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "hi-IN", "ko-KR", "zh-Hans" })
            {
                LocalizationHelper.CurrentLanguageCode = language;
                foreach (var key in new[] { "Information", "Confirmation", "Warning", "Error", "UpdateAvailableTitle" })
                {
                    var localized = LocalizationHelper.GetString(key);
                    Assert(((Dictionary<string, string>)languageField.GetValue(null)!).ContainsKey(key),
                        language + ": generic title resource exists: " + key);
                    var title = "Fast Explorer - " + localized;
                    Assert(Resolve(localized) == title && Resolve(key) == title && Resolve(title) == title,
                        language + ": generic title localized, branded once and idempotent: " + key);
                }
                foreach (var key in new[] { "FileOverwriteConfirmTitle", "CopyErrorTitle", "MoveErrorTitle", "DeleteConfirmTitle", "RenameTitle", "LanguageChangedTitle", "Network" })
                {
                    var title = LocalizationHelper.GetString(key);
                    Assert(Resolve(title) == title, language + ": specific title preserved: " + key);
                }
                Assert(Resolve("Custom Error Details") == "Custom Error Details" && Resolve("Fast Explorer") == "Fast Explorer",
                    language + ": arbitrary specific and application-only titles preserved");
                Assert(Resolve(null) == "Fast Explorer" && Resolve("") == "Fast Explorer" && Resolve("  ") == "Fast Explorer",
                    language + ": missing title identifies application without inventing severity");
                var current = (Dictionary<string, string>)languageField.GetValue(null)!;
                try
                {
                    // Missing keys in an otherwise loaded locale use readable English fallbacks.
                    languageField.SetValue(null, new Dictionary<string, string>());
                    Assert(Resolve("Error") == "Fast Explorer - Error" && Resolve("UpdateAvailableTitle") == "Fast Explorer - Update Available" && Resolve(null) == "Fast Explorer",
                        language + ": missing resources have readable title fallbacks");
                    Assert(Resolve("エラー") == "Fast Explorer - Error" && Resolve("情報") == "Fast Explorer - Information" && Resolve("コピーエラー") == "コピーエラー",
                        language + ": legacy generic defaults are branded without changing specific titles when resources are missing");
                }
                finally { languageField.SetValue(null, current); }
            }
        }
        finally { LocalizationHelper.CurrentLanguageCode = originalLanguage; }
    }

    private static void CheckUpdateNotification(Window owner, string theme)
    {
        string originalLanguage = LocalizationHelper.CurrentLanguageCode;
        try
        {
            foreach (var language in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "hi-IN", "ko-KR", "zh-Hans" })
            {
                LocalizationHelper.CurrentLanguageCode = language;
                Exception? failure = null;
                var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(50) };
                timer.Tick += (_, _) =>
                {
                    timer.Stop();
                    var box = Application.Current.Windows.OfType<MessageBox>().Single();
                    try
                    {
                        Assert(box.Owner == owner && box.IsVisible && box.Title == "Fast Explorer - " + LocalizationHelper.GetString("UpdateAvailableTitle"),
                            theme + language + ": real update notification identifies application and retains owner");
                        Assert(box.PrimaryButtonText == LocalizationHelper.GetString("OpenMicrosoftStore") && box.CloseButtonText == LocalizationHelper.GetString("Later"),
                            theme + language + ": update actions localized");
                        Assert(box.Content is string content && content.Contains("Fast Explorer") && content.Contains("Microsoft Store") && content.Contains('\n'),
                            theme + language + ": update body identifies application and store on separate lines");
                    }
                    catch (Exception ex) { failure = ex; }
                    finally { box.TemplateButtonCommand.Execute(MessageBoxButton.Close); }
                };
                timer.Start();
                var result = FastExplorer.StoreAutoUpdater.ShowUpdateAvailableDialogAsync(owner).GetAwaiter().GetResult();
                if (failure != null) throw failure;
                Assert(!result, theme + language + ": Later returns false and does not open store");
            }
            LocalizationHelper.CurrentLanguageCode = "en-US";
            foreach (var choice in new[] { MessageBoxButton.Primary, MessageBoxButton.Close, (MessageBoxButton?)null })
            {
                var box = new MessageBox { Owner = owner, Title = LocalizationHelper.GetString("Confirmation"), Content = "Decision", PrimaryButtonText = "Yes", CloseButtonText = "No" };
                var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(50) };
                timer.Tick += (_, _) => { timer.Stop(); if (choice is {} button) box.TemplateButtonCommand.Execute(button); else ((Window)box).Close(); };
                timer.Start();
                var show = typeof(FastExplorer.App).Assembly.GetType("FastExplorer.Helpers.MessageBoxPresentation")!.GetMethod("ShowCenteredAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
                var result = ((Task<MessageBoxResult>)show.Invoke(null, [box])!).GetAwaiter().GetResult();
                Assert(result == (choice == MessageBoxButton.Primary ? MessageBoxResult.Primary : MessageBoxResult.None),
                    theme + ": branded confirmation retains primary, negative and window-close results: " + choice);
            }
        }
        finally { LocalizationHelper.CurrentLanguageCode = originalLanguage; }
    }
}
