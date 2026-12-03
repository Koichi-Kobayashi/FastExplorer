using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using FastExplorer.Services;
using Wpf.Ui.Appearance;

internal static partial class Program
{
    private static void CheckTrialTheme(Application app, WindowSettingsService service, FrameworkElement trial)
    {
        var original = ApplicationThemeManager.GetAppTheme();
        var settings = new WindowSettings { ThemeColorCode = "#CAE2F4", ThemeSecondaryColorCode = "#EFF6FC" };
        try
        {
            ApplicationThemeManager.Apply(ApplicationTheme.Light, updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(settings);
            Pump();
            CheckResources();
            Assert(Solid("Background").Color == Color.FromRgb(0xCA, 0xE2, 0xF4) &&
                Solid("HeaderBackground").Color == Color.FromRgb(0xEF, 0xF6, 0xFC) &&
                Solid("SelectionBackground").Color == Color.FromRgb(0xB6, 0xCE, 0xE0),
                "The live trial grid uses the FastExplorer light theme and its configured accent.");

            ApplicationThemeManager.Apply(ApplicationTheme.Dark, updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(settings);
            Pump();
            CheckResources();
            Assert(Solid("Background").Color == Color.FromRgb(0x1E, 0x1E, 0x1E) &&
                Solid("HeaderBackground").Color == Color.FromRgb(0x25, 0x25, 0x26) &&
                Solid("SelectionBackground").Color == Color.FromRgb(0x0A, 0x0A, 0x0A) &&
                ((SolidColorBrush)trial.GetValue(Control.ForegroundProperty)).Color == Colors.White,
                "Switching to dark mode updates the same live grid, including its foreground and selection.");

            ApplicationThemeManager.Apply(ApplicationTheme.Light, updateAccent: false);
            settings.ThemeColorCode = "#F5DDCC";
            FastExplorer.App.ApplyThemeColorFromSettings(settings);
            Pump();
            CheckResources();
            Assert(Solid("SelectionBackground").Color == Color.FromRgb(0xE1, 0xC9, 0xB8),
                "A second accent applied at runtime replaces the previous selection colour.");
        }
        finally
        {
            ApplicationThemeManager.Apply(original, updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(service.GetSettings());
            Pump();
        }

        void CheckResources()
        {
            Check("Background", "ApplicationBackgroundBrush");
            Check("HeaderBackground", "ControlFillColorDefaultBrush");
            Check("SeparatorBrush", "ControlStrokeColorDefaultBrush");
            Check("SelectionBackground", "AccentFillColorSecondaryBrush");
            Check("FocusBorderBrush", "TextFillColorSecondaryBrush");
            Assert(ReferenceEquals(trial.GetValue(Control.ForegroundProperty), app.FindResource("TextFillColorPrimaryBrush")),
                "The trial foreground uses the current theme resource.");
            var selection = Solid("SelectionBackground");
            var marquee = Solid("MarqueeBackground");
            Assert(selection.Color == marquee.Color && Math.Abs(marquee.Opacity - selection.Opacity * 0.3) < 0.001,
                "The marquee uses the current accent with a translucent fill.");
        }
        void Check(string property, string resource) =>
            Assert(ReferenceEquals(Solid(property), app.FindResource(resource)), $"{property} tracks {resource}.");
        SolidColorBrush Solid(string property) =>
            (SolidColorBrush)trial.GetType().GetProperty(property)!.GetValue(trial)!;
    }
}
