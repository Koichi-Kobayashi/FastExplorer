using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using Wpf.Ui.Appearance;

internal static partial class Program
{
    private static void CheckDetailsTheme(Application app, WindowSettingsService service, DataGrid? standard, FrameworkElement? trial, ExplorerPageViewModel pageModel)
    {
        var original = ApplicationThemeManager.GetAppTheme();
        var settings = new WindowSettings { ThemeColorCode = "#CAE2F4", ThemeSecondaryColorCode = "#EFF6FC" };
        try
        {
            ApplicationThemeManager.Apply(ApplicationTheme.Light, updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(settings);
            Pump();
            CheckResources();
            var light = CheckSurfaces();


            ApplicationThemeManager.Apply(ApplicationTheme.Dark, updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(settings);
            Pump();
            CheckResources();
            var dark = CheckSurfaces();
            Assert(dark.R < 64 && (trial is null || ((SolidColorBrush)trial.GetValue(Control.ForegroundProperty)).Color == Colors.White),
                "The list stays dark and the trial uses the dark foreground and selection.");

            ApplicationThemeManager.Apply(ApplicationTheme.Light, updateAccent: false);
            settings.ThemeColorCode = "#F5DDCC";
            settings.ThemeSecondaryColorCode = "#FCF1E8";
            FastExplorer.App.ApplyThemeColorFromSettings(settings);
            Pump();
            CheckResources();
            var warm = CheckSurfaces();
            Assert(light.B > light.R && warm.R > warm.B, "Changing the accent retints the open list.");

        }
        finally
        {
            ApplicationThemeManager.Apply(original, updateAccent: false);
            FastExplorer.App.ApplyThemeColorFromSettings(service.GetSettings());
            Pump();
        }

        Color CheckSurfaces()
        {
            var navigation = ((SolidColorBrush)app.FindResource("TabAndNavigationBackgroundBrush")).Color;
            var body = (SolidColorBrush)app.FindResource("FileDetailsBackgroundBrush");
            var header = (SolidColorBrush)app.FindResource("FileDetailsHeaderBackgroundBrush");
            Assert(body.Color.R > header.Color.R && header.Color.R > navigation.R,
                "The body is lighter than the header and the navigation surface.");
            if (standard is not null) Assert(ReferenceEquals(standard.Background, body), "The standard DataGrid follows the current list palette.");
            var selection = (SolidColorBrush)app.FindResource("FileDetailsSelectionBackgroundBrush");
            var hover = (SolidColorBrush)app.FindResource("SubtleFillColorTertiaryBrush");
            Assert(hover.Color.A < selection.Color.A && selection.Color.A <= 25 &&
                selection.Color.R == (body.Color.R < 64 ? 255 : 0),
                "Selection has slightly more contrast than hover and preserves the list tint in both themes.");
            if (standard?.IsVisible == true)
            {
                var cell = Descendants<System.Windows.Controls.Primitives.DataGridColumnHeader>(standard).First(h => h.Column is not null);
                var surface = (Panel)cell.Template.FindName("HeaderSurface", cell);
                Assert(ReferenceEquals(surface.Background, header), "The standard header uses the shared list header colour.");
                CheckStandardSelection(standard, selection);
            }
            return body.Color;
        }

        void CheckStandardSelection(DataGrid standard, Brush selection)
        {
            var previous = pageModel.IsRowSelectionFirstColumnOnly;
            try
            {
                standard.SelectedIndex = 0;
                standard.ScrollIntoView(standard.SelectedItem);
                standard.UpdateLayout();
                var row = (DataGridRow)standard.ItemContainerGenerator.ContainerFromIndex(0);
                pageModel.IsRowSelectionFirstColumnOnly = false;
                Pump();
                Assert(ReferenceEquals(row.Background, selection), "Standard full-row selection uses the muted fill.");
                pageModel.IsRowSelectionFirstColumnOnly = true;
                Pump();
                var name = Descendants<DataGridCell>(row).First(cell => cell.Column.DisplayIndex == 0);
                Assert(ReferenceEquals(name.Background, selection) && !ReferenceEquals(row.Background, selection),
                    "Standard name-only selection uses the same fill without tinting the row.");
            }
            finally { pageModel.IsRowSelectionFirstColumnOnly = previous; }
        }

        void CheckResources()
        {
            if (trial is null) return;
            Check("Background", "FileDetailsBackgroundBrush");
            Check("HeaderBackground", "FileDetailsHeaderBackgroundBrush");
            Check("SeparatorBrush", "ControlStrokeColorDefaultBrush");
            Check("SelectionBackground", "FileDetailsSelectionBackgroundBrush");
            Check("RowHoverBackground", "SubtleFillColorTertiaryBrush");
            Check("FocusBorderBrush", "TextFillColorSecondaryBrush");
            Assert(ReferenceEquals(trial.GetValue(Control.ForegroundProperty), app.FindResource("TextFillColorPrimaryBrush")),
                "The trial foreground uses the current theme resource.");
            var selection = Solid("SelectionBackground");
            var marquee = Solid("MarqueeBackground");
            Assert(selection.Color == marquee.Color && Math.Abs(marquee.Opacity - selection.Opacity * 0.65) < 0.001,
                "The marquee keeps a lighter version of the selection fill.");
        }
        void Check(string property, string resource) =>
            Assert(ReferenceEquals(Solid(property), app.FindResource(resource)), $"{property} tracks {resource}.");
        SolidColorBrush Solid(string property) =>
            (SolidColorBrush)trial!.GetType().GetProperty(property)!.GetValue(trial)!;
    }
}
