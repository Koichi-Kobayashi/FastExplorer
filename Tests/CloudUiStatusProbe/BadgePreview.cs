using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Application = System.Windows.Application;
using Image = System.Windows.Controls.Image;
using Orientation = System.Windows.Controls.Orientation;
using Binding = System.Windows.Data.Binding;
using Brushes = System.Windows.Media.Brushes;
using DataGrid = System.Windows.Controls.DataGrid;
using Control = System.Windows.Controls.Control;
using Color = System.Windows.Media.Color;

internal static class BadgePreview
{
    [StructLayout(LayoutKind.Sequential)] private struct Key { public Guid Id; public uint Pid; }
    [DllImport("propsys.dll")] private static extern int PSGetImageReferenceForValue(ref Key key, IntPtr value, out IntPtr reference);
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)] private static extern int PathParseIconLocationW(System.Text.StringBuilder location);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHDefExtractIconW(string file, int index, uint flags, out IntPtr icon, IntPtr small, uint pixels);
    [DllImport("user32.dll")] private static extern bool DestroyIcon(IntPtr icon);
    internal sealed record Row(string Name, ImageSource[] Images, string Tooltip);
    private static BitmapSource? Load(string reference, int pixels)
    {
        var location = new System.Text.StringBuilder(Environment.ExpandEnvironmentVariables(reference), 32768);
        int index = PathParseIconLocationW(location); IntPtr icon = IntPtr.Zero;
        try
        {
            if (SHDefExtractIconW(location.ToString(), index, 0, out icon, IntPtr.Zero, (uint)pixels) != 0 || icon == IntPtr.Zero) return null;
            var bitmap = Imaging.CreateBitmapSourceFromHIcon(icon, Int32Rect.Empty, BitmapSizeOptions.FromWidthAndHeight(pixels, pixels)); bitmap.Freeze(); return bitmap;
        }
        finally { if (icon != IntPtr.Zero) DestroyIcon(icon); }
    }
    private static string? SyncReference(uint state)
    {
        var value = Marshal.AllocHGlobal(24); IntPtr reference = IntPtr.Zero;
        try
        {
            for (int i = 0; i < 24; i++) Marshal.WriteByte(value, i, 0);
            Marshal.WriteInt16(value, 19); Marshal.WriteInt32(value, 8, (int)state);
            var key = new Key { Id = new("E77E90DF-6271-4F5B-834F-2DD1F245DDA4"), Pid = 3 };
            return PSGetImageReferenceForValue(ref key, value, out reference) >= 0 && reference != IntPtr.Zero ? Marshal.PtrToStringUni(reference) : null;
        }
        finally { if (reference != IntPtr.Zero) Marshal.FreeCoTaskMem(reference); Marshal.FreeHGlobal(value); }
    }
    internal static void Render(JsonElement rows)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var values = rows.EnumerateArray().Where(r => r.GetProperty("kind").GetString() == "IPropertyStore.GetValue").ToArray();
        var paths = rows.EnumerateArray().Where(r => r.GetProperty("kind").GetString() == "UIStatus").Select(r => r.GetProperty("path").GetString()!).Distinct().ToArray();
        foreach (double scale in new[] { 1d, 1.25, 1.5 }) foreach (bool dark in new[] { false, true })
        {
            var items = new List<Row>(); int pixels = (int)Math.Ceiling(16 * scale);
            foreach (string path in paths)
            {
                var entries = values.Where(r => r.GetProperty("source").GetString()!.StartsWith(path + "/", StringComparison.Ordinal)).ToArray();
                var images = new List<ImageSource>(); var labels = new List<string>();
                var sync = entries.FirstOrDefault(r => r.GetProperty("property").GetString() == "System.StorageProviderState");
                if (sync.ValueKind != JsonValueKind.Undefined && sync.GetProperty("type").GetInt32() == 19)
                {
                    uint state = sync.GetProperty("value").GetUInt32(); var reference = SyncReference(state);
                    if (reference != null && Load(reference, pixels) is { } bitmap) images.Add(bitmap);
                    labels.Add(state switch { 1 => "オンライン専用", 2 => "ローカルで利用可能", 3 => "常に保持", _ => "同期状態 " + state });
                }
                foreach (var entry in entries.Where(r => r.GetProperty("property").GetString() == "System.ItemCustomState.IconReferences"))
                    foreach (var reference in entry.GetProperty("value").EnumerateArray())
                        if (reference.GetString() is { } text && Load(text, pixels) is { } bitmap) images.Add(bitmap);
                foreach (var entry in entries.Where(r => r.GetProperty("property").GetString() == "System.ItemCustomState.Values"))
                    labels.AddRange(entry.GetProperty("value").EnumerateArray().Select(e => e.GetString()!));
                items.Add(new(Path.GetFileName(path), images.ToArray(), string.Join(" / ", labels)));
            }
            var grid = new DataGrid { AutoGenerateColumns = false, IsReadOnly = true, CanUserAddRows = false, ItemsSource = items, RowHeight = 22,
                Background = dark ? Brushes.Black : Brushes.White, Foreground = dark ? Brushes.White : Brushes.Black,
                RowBackground = dark ? Brushes.Black : Brushes.White, HeadersVisibility = DataGridHeadersVisibility.Column };
            var header = new Style(typeof(System.Windows.Controls.Primitives.DataGridColumnHeader));
            header.Setters.Add(new Setter(Control.BackgroundProperty, dark ? new SolidColorBrush(Color.FromRgb(40, 40, 40)) : Brushes.WhiteSmoke));
            header.Setters.Add(new Setter(Control.ForegroundProperty, dark ? Brushes.White : Brushes.Black));
            grid.ColumnHeaderStyle = header;
            grid.Columns.Add(new DataGridTextColumn { Header = "名前", Binding = new Binding(nameof(Row.Name)), Width = 250 });
            var strip = new FrameworkElementFactory(typeof(ItemsControl)); strip.SetBinding(ItemsControl.ItemsSourceProperty, new Binding(nameof(Row.Images)));
            strip.SetBinding(FrameworkElement.ToolTipProperty, new Binding(nameof(Row.Tooltip)));
            strip.SetValue(FrameworkElement.HorizontalAlignmentProperty, System.Windows.HorizontalAlignment.Center);
            var panel = new FrameworkElementFactory(typeof(StackPanel)); panel.SetValue(StackPanel.OrientationProperty, Orientation.Horizontal);
            strip.SetValue(ItemsControl.ItemsPanelProperty, new ItemsPanelTemplate(panel));
            var image = new FrameworkElementFactory(typeof(Image)); image.SetBinding(Image.SourceProperty, new Binding());
            image.SetValue(FrameworkElement.WidthProperty, 16d); image.SetValue(FrameworkElement.HeightProperty, 16d); image.SetValue(FrameworkElement.MarginProperty, new Thickness(1, 0, 1, 0));
            strip.SetValue(ItemsControl.ItemTemplateProperty, new DataTemplate { VisualTree = image });
            grid.Columns.Add(new DataGridTemplateColumn { Header = "状態", Width = 56, MinWidth = 40, CanUserSort = false, CellTemplate = new DataTemplate { VisualTree = strip } });
            grid.Columns.Add(new DataGridTextColumn { Header = "Tooltip", Binding = new Binding(nameof(Row.Tooltip)), Width = 220 });
            var window = new Window { Title = "Independent UIStatus DataGrid preview", Content = grid, Width = 580, Height = 180, Left = -10000, Top = -10000, ShowInTaskbar = false, ShowActivated = false };
            window.Show(); window.UpdateLayout();
            var frame = new DispatcherFrame(); window.Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false)); Dispatcher.PushFrame(frame);
            var target = new RenderTargetBitmap((int)Math.Ceiling(grid.ActualWidth * scale), (int)Math.Ceiling(grid.ActualHeight * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32); target.Render(grid);
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(target)); Directory.CreateDirectory("logs");
            string output = Path.GetFullPath($"logs/uistatus-datagrid-{(dark ? "dark" : "light")}-{scale.ToString(System.Globalization.CultureInfo.InvariantCulture)}.png");
            using (var file = File.Create(output)) encoder.Save(file);
            Console.Error.WriteLine($"PREVIEW {output}; icons=" + string.Join(",", items.Select(i => i.Name + ":" + i.Images.Length)));
            window.Close();
        }
        app.Shutdown();
    }
}
