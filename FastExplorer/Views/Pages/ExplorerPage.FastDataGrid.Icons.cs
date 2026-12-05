#if FASTDATAGRID_DETAILS
using System.Collections.Specialized;
using System.ComponentModel;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Threading;
using FastDataGrid;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    internal ShellOverlayCache FastDetailsShellOverlayCache { get; init; } = ShellOverlayCache.Shared;

    private readonly record struct FastDetailsColumnViewport(int First, int End, Rect Bounds, double ColumnLeft, double FirstRowTop);

    private static bool TryGetDetailsColumnViewport(FastGrid fastGrid, ScrollViewer scroll, int column, out FastDetailsColumnViewport viewport)
    {
        viewport = default;
        if (column < 0 || scroll.ViewportHeight <= 0 || !fastGrid.IsVisible) return false;
        var offset = fastGrid.VerticalOffset;
        var (first, end) = fastGrid.GetVisibleRowRange();
        if (first >= end) return false;

        var firstCell = fastGrid.GetVisibleCellBounds(first, column);
        var lastCell = fastGrid.GetVisibleCellBounds(end - 1, column);
        if (firstCell.IsEmpty || lastCell.IsEmpty) return false;

        // 行や列の端が隠れている場合も、描画位置は実際のセル先頭から計算する。
        double clippedWidth = Math.Max(0, fastGrid.HorizontalOffset - fastGrid.Columns.Take(column).Sum(c => c.Width));
        viewport = new(first, end, new Rect(firstCell.TopLeft, lastCell.BottomRight),
            firstCell.Left - clippedWidth, firstCell.Top - Math.Max(0, offset - fastGrid.GetRowVerticalOffset(first)));
        return true;
    }

    private static Canvas AddDetailsColumnOverlay(FastGrid fastGrid, Grid host, RectangleGeometry clip)
    {
        var canvas = new Canvas { IsHitTestVisible = false, Clip = clip };
        Grid.SetRow(canvas, Grid.GetRow(fastGrid));
        Grid.SetColumn(canvas, Grid.GetColumn(fastGrid));
        Grid.SetRowSpan(canvas, Grid.GetRowSpan(fastGrid));
        Grid.SetColumnSpan(canvas, Grid.GetColumnSpan(fastGrid));
        host.Children.Insert(host.Children.IndexOf(fastGrid) + 1, canvas);
        return canvas;
    }

    private sealed class FastDetailsFileIcons : IDisposable
    {
        private readonly FastGrid fastGrid;
        private readonly Grid host;
        private readonly IndexedFileView source;
        private readonly FastDataGridTextColumn name;
        private readonly ScrollViewer scroll;
        private readonly ShellOverlayCache cache;
        private readonly Canvas overlay;
        private readonly RectangleGeometry clip = new();
        private readonly FileIconConverter fallback = new();
        private readonly Dictionary<int, ShellIconImage> icons = new();
        private readonly Stack<ShellIconImage> recycled = new();
        private DispatcherOperation? pending;
        private int firstDrawn, endDrawn;

        internal FastDetailsFileIcons(FastGrid fastGrid, Grid host, IndexedFileView source, FastDataGridTextColumn name, ShellOverlayCache cache)
        {
            this.fastGrid = fastGrid;
            this.host = host;
            this.source = source;
            this.name = name;
            this.cache = cache;
            scroll = (ScrollViewer)fastGrid.Child;
            overlay = AddDetailsColumnOverlay(fastGrid, host, clip);
            fastGrid.LayoutUpdated += LayoutChanged;
            fastGrid.IsVisibleChanged += VisibilityChanged;
            scroll.ScrollChanged += ScrollChanged;
            source.CollectionChanged += RowsChanged;
            PropertyChangedEventManager.AddHandler(CutClipboardState.Current, CutChanged, nameof(CutClipboardState.Revision));
            CutChanged(null, null);
            QueueUpdate();
        }

        private void CutChanged(object? sender, PropertyChangedEventArgs? e)
        {
            // 切り取り中だけ名前の描画でパスを照合し、スクロールや選択の状態は維持する。
            name.TextOpacitySelector = CutClipboardState.Current.HasCutItems
                ? static item => CutOpacityExtension.NameOpacity((item as FileSystemItem)?.FullPath)
                : null;
        }

        private void LayoutChanged(object? sender, EventArgs e) => QueueUpdate();
        private void VisibilityChanged(object sender, DependencyPropertyChangedEventArgs e) => QueueUpdate();
        private void ScrollChanged(object sender, ScrollChangedEventArgs e) => QueueUpdate();
        private void RowsChanged(object? sender, NotifyCollectionChangedEventArgs e) => QueueUpdate();

        private void QueueUpdate() => pending ??= fastGrid.Dispatcher.InvokeAsync(Update, DispatcherPriority.Loaded);

        private void Update()
        {
            pending = null;
            if (!TryGetDetailsColumnViewport(fastGrid, scroll, fastGrid.Columns.IndexOf(name), out var viewport))
            {
                Clear();
                return;
            }

            // FastDataGrid の先頭画像と同じ余白を使い、名前やリネーム欄の開始位置を揃える。
            const double padding = 8;
            double slot = Math.Min(name.Width, name.LeadingImageSize + padding);
            double size = Math.Min(slot - padding, fastGrid.RowHeight - 4);
            double left = viewport.ColumnLeft + (slot - size) / 2;
            if (size <= 0 || left >= viewport.Bounds.Right || left + size <= viewport.Bounds.Left)
            {
                Clear();
                return;
            }

            var bounds = new Rect(fastGrid.TranslatePoint(viewport.Bounds.TopLeft, overlay),
                fastGrid.TranslatePoint(viewport.Bounds.BottomRight, overlay));
            if (clip.Rect != bounds) clip.Rect = bounds;
            var origin = fastGrid.TranslatePoint(new Point(left, viewport.FirstRowTop + (fastGrid.RowHeight - size) / 2), overlay);
            for (int row = firstDrawn; row < Math.Min(viewport.First, endDrawn); row++) Remove(row);
            for (int row = Math.Max(viewport.End, firstDrawn); row < endDrawn; row++) Remove(row);
            for (int row = viewport.First; row < viewport.End; row++)
            {
                if (!icons.TryGetValue(row, out var icon))
                {
                    icon = recycled.TryPop(out var existing) ? existing : CreateIcon();
                    icons.Add(row, icon);
                    overlay.Children.Add(icon);
                }
                icon.DataContext = source[row];
                icon.Width = icon.Height = size;
                // スクロール中はアイコンの表示位置だけを変え、親の再レイアウトを要求しない。
                var position = (TranslateTransform)icon.RenderTransform;
                position.X = origin.X;
                position.Y = origin.Y + fastGrid.GetRowVerticalOffset(row) - fastGrid.GetRowVerticalOffset(viewport.First);
            }
            firstDrawn = viewport.First;
            endDrawn = viewport.End;
        }

        private ShellIconImage CreateIcon()
        {
            // 実ファイルの Shell キャッシュ・再取得・フォールバックは標準表示と共有する。
            var icon = new ShellIconImage(cache)
            {
                UseLayoutRounding = true, SnapsToDevicePixels = true, RenderTransform = new TranslateTransform()
            };
            RenderOptions.SetBitmapScalingMode(icon, BitmapScalingMode.HighQuality);
            BindingOperations.SetBinding(icon, ShellIconImage.ItemProperty, new Binding(nameof(FileSystemItem.IconItem)));
            BindingOperations.SetBinding(icon, UIElement.OpacityProperty, new CutOpacityExtension { Icon = true }.CreateBinding());
            BindingOperations.SetBinding(icon, ShellIconImage.FallbackSourceProperty,
                new Binding(nameof(FileSystemItem.IconItem)) { Converter = fallback });
            return icon;
        }

        private void Remove(int row)
        {
            if (!icons.Remove(row, out var icon)) return;
            icon.DataContext = null;
            overlay.Children.Remove(icon);
            recycled.Push(icon);
        }

        private void Clear()
        {
            for (int row = firstDrawn; row < endDrawn; row++) Remove(row);
            firstDrawn = endDrawn = 0;
            recycled.Clear();
        }

        public void Dispose()
        {
            fastGrid.LayoutUpdated -= LayoutChanged;
            fastGrid.IsVisibleChanged -= VisibilityChanged;
            scroll.ScrollChanged -= ScrollChanged;
            source.CollectionChanged -= RowsChanged;
            PropertyChangedEventManager.RemoveHandler(CutClipboardState.Current, CutChanged, nameof(CutClipboardState.Revision));
            pending?.Abort();
            pending = null;
            Clear();
            host.Children.Remove(overlay);
        }
    }
}
#endif
