using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace FastExplorer.Controls;

public sealed class PathEllipsisTextBlock : TextBlock
{
    public static readonly DependencyProperty SourceTextProperty = DependencyProperty.Register(
        nameof(SourceText), typeof(string), typeof(PathEllipsisTextBlock),
        new PropertyMetadata(string.Empty, OnDisplayInputChanged));

    public static readonly DependencyProperty IsPathProperty = DependencyProperty.Register(
        nameof(IsPath), typeof(bool), typeof(PathEllipsisTextBlock),
        new PropertyMetadata(false, OnDisplayInputChanged));

    public string? SourceText { get => (string?)GetValue(SourceTextProperty); set => SetValue(SourceTextProperty, value); }
    public bool IsPath { get => (bool)GetValue(IsPathProperty); set => SetValue(IsPathProperty, value); }

    static PathEllipsisTextBlock()
    {
        foreach (var property in new[]
        {
            FontFamilyProperty, FontSizeProperty, FontStyleProperty, FontWeightProperty, FontStretchProperty,
            LanguageProperty, FlowDirectionProperty, PaddingProperty, TextOptions.TextFormattingModeProperty
        })
            property.OverrideMetadata(typeof(PathEllipsisTextBlock), new FrameworkPropertyMetadata(OnDisplayInputChanged));
    }

    public PathEllipsisTextBlock() => SizeChanged += (_, e) =>
    {
        if (e.WidthChanged) UpdateText();
    };

    private static void OnDisplayInputChanged(DependencyObject sender, DependencyPropertyChangedEventArgs e) =>
        ((PathEllipsisTextBlock)sender).UpdateText();

    protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
    {
        base.OnDpiChanged(oldDpi, newDpi);
        UpdateText();
    }

    private void UpdateText()
    {
        var source = SourceText ?? string.Empty;
        var width = ActualWidth - Padding.Left - Padding.Right;
        if (!IsPath || source.Length == 0 || width <= 0)
        {
            Text = source;
            return;
        }

        var typeface = new Typeface(FontFamily, FontStyle, FontWeight, FontStretch);
        var culture = Language.GetSpecificCulture();
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var formattingMode = TextOptions.GetTextFormattingMode(this);
        bool Fits(string value) => new FormattedText(value, culture, FlowDirection, typeface, FontSize,
            Brushes.Black, null, formattingMode, dpi).WidthIncludingTrailingWhitespace <= width;

        Text = Fits(source) ? source : Abbreviate(source, Fits);
    }

    private static string Abbreviate(string path, Func<string, bool> fits)
    {
        var separatorIndex = path.TrimEnd('\\', '/').LastIndexOfAny(['\\', '/']);
        var leaf = path[(separatorIndex + 1)..];
        if (separatorIndex >= 0)
        {
            var separator = path[separatorIndex];
            var shortened = $"…{separator}{leaf}";
            var root = Path.GetPathRoot(path);
            if (!string.IsNullOrEmpty(root) && root.Length <= separatorIndex + 1)
            {
                var prefix = path[..root.Length];
                if (prefix[^1] is not ('\\' or '/')) prefix += separator;
                if (fits(prefix + shortened)) return prefix + shortened;
            }
            if (fits(shortened)) return shortened;
        }
        if (fits(leaf)) return leaf;

        // Trim only whole text elements and retain the tail, including the extension.
        var starts = StringInfo.ParseCombiningCharacters(leaf);
        var first = 0;
        var last = starts.Length;
        while (first < last)
        {
            var middle = first + (last - first) / 2;
            if (fits("…" + leaf[starts[middle]..])) last = middle;
            else first = middle + 1;
        }
        return first == starts.Length ? "…" : "…" + leaf[starts[first]..];
    }
}
