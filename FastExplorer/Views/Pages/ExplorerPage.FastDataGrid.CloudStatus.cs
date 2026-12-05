#if FASTDATAGRID_DETAILS
using System.Collections.Specialized;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using FastDataGrid;
using FastExplorer.Controls;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private sealed class FastDetailsCloudStatus : IDisposable
    {
        private const double CellPadding = 8;
        private static readonly TimeSpan MaxBadgeWait = TimeSpan.FromMilliseconds(300);
        private readonly FastGrid fastGrid;
        private readonly Grid host;
        private readonly IndexedFileView source;
        private readonly ExplorerViewModel model;
        private readonly FastDetailsColumnSettings columns;
        private readonly CloudStatusSession session;
        private readonly ScrollViewer scroll;
        private readonly FastDataGridImageColumn column;
        private readonly Dictionary<int, CloudStatusImage> badges = new();
        private Canvas? overlay;
        private RectangleGeometry? clip;
        private DispatcherOperation? pendingColumns;
        private DispatcherOperation? pendingUpdate;
        private DispatcherOperation? pendingBadgePublish;
        private DispatcherTimer? badgeDeadline;
        private int firstDrawn, endDrawn;

        internal FastDetailsCloudStatus(FastGrid fastGrid, Grid host, IndexedFileView source,
            ExplorerViewModel model, FastDetailsColumnSettings columns)
        {
            this.fastGrid = fastGrid;
            this.host = host;
            this.source = source;
            this.model = model;
            this.columns = columns;
            column = columns.CloudColumn!;
            scroll = (ScrollViewer)fastGrid.Child;
            session = model.CloudStatus;
            session.PropertyChanged += SessionChanged;
            columns.SettingsApplied += SessionChanged;
            ApplyColumnLayout();
        }

        private void SessionChanged(object? sender, EventArgs e) => QueueColumnLayout();

        private void QueueColumnLayout() =>
            pendingColumns ??= fastGrid.Dispatcher.InvokeAsync(ApplyColumnLayout, DispatcherPriority.DataBind);

        private void ApplyColumnLayout()
        {
            pendingColumns = null;
            var waiting = columns.WantsCloudColumn && session.IsResolvingEligibility;
            var hasStatus = columns.WantsCloudColumn && session.IsEligible;
            // 対象フォルダーか分かるまで初回表示を待ち、列の位置は既存の列設定から決める。
            if (!waiting) columns.SetCloudEligibility(session.IsEligible);
            fastGrid.Visibility = waiting ? Visibility.Hidden : Visibility.Visible;
            if (!hasStatus || !session.IsActive) HideBadges();
            else QueueUpdate();
        }
        private void RowsChanged(object? sender, NotifyCollectionChangedEventArgs e) => QueueUpdate();
        private void LayoutChanged(object? sender, EventArgs e) => QueueUpdate();
        private void ScrollChanged(object sender, ScrollChangedEventArgs e) => QueueUpdate();

        private void QueueUpdate()
        {
            // セッションや列設定の通知が WPF のツリー走査中に届いても、子要素の変更は後で行う。
            pendingUpdate ??= fastGrid.Dispatcher.InvokeAsync(Update, DispatcherPriority.Loaded);
        }

        private void Update()
        {
            pendingUpdate = null;
            if (!columns.WantsCloudColumn || !session.IsEligible || !session.IsActive)
            {
                HideBadges();
                return;
            }

            if (overlay is null) ShowBadges();
            if (!TryGetDetailsColumnViewport(fastGrid, scroll, fastGrid.Columns.IndexOf(column), out var viewport))
            {
                ClearBadges();
                return;
            }

            var bounds = new Rect(fastGrid.TranslatePoint(viewport.Bounds.TopLeft, overlay!),
                fastGrid.TranslatePoint(viewport.Bounds.BottomRight, overlay!));
            if (clip!.Rect != bounds) clip.Rect = bounds;

            var origin = fastGrid.TranslatePoint(new Point(viewport.ColumnLeft + CellPadding, viewport.FirstRowTop), overlay!);
            int first = viewport.First, end = viewport.End;
            double rowHeight = fastGrid.RowHeight;
            double iconSize = model.CloudStatusIconSize;
            bool viewportChanged = firstDrawn != first || endDrawn != end;
            for (int row = firstDrawn; row < Math.Min(first, endDrawn); row++) RemoveBadge(row);
            for (int row = Math.Max(end, firstDrawn); row < endDrawn; row++) RemoveBadge(row);
            for (int row = first; row < end; row++)
            {
                var item = source[row].IconItem;
                if (!badges.TryGetValue(row, out var badge))
                {
                    // 標準表示と同じコントロールに、可視行の要求・キャンセル・画像描画を任せる。
                    // 描画だけを保留し、既存の可視判定と取得処理は動かし続ける。
                    badge = new CloudStatusImage(session.Cache) { Session = session, Opacity = 0 };
                    badge.PresentationReadyChanged += BadgeReadyChanged;
                    badges.Add(row, badge);
                    overlay!.Children.Add(badge);
                }
                badge.Item = item;
                badge.Height = iconSize;
                Canvas.SetLeft(badge, origin.X);
                Canvas.SetTop(badge, origin.Y + fastGrid.GetRowVerticalOffset(row) - fastGrid.GetRowVerticalOffset(first) + (rowHeight - iconSize) / 2);
            }
            firstDrawn = first;
            endDrawn = end;
            if (viewportChanged)
            {
                badgeDeadline?.Stop();
                QueueBadgePublish();
            }
        }

        private void BadgeReadyChanged(object? sender, EventArgs e)
        {
            if (sender is CloudStatusImage { IsPresentationReady: false } badge) badge.Opacity = 0;
            QueueBadgePublish();
        }

        private void QueueBadgePublish() => pendingBadgePublish ??=
            fastGrid.Dispatcher.InvokeAsync(() =>
            {
                pendingBadgePublish = null;
                PublishBadges(deadlineReached: false);
            }, DispatcherPriority.Background);

        private void PublishBadges(bool deadlineReached)
        {
            // 読み込み済みの行はスクロール中も維持し、新しい行は準備が整ったところでまとめて表示する。
            bool hasReady = false, hasWaiting = false;
            foreach (var badge in badges.Values)
            {
                if (badge.Opacity != 0) continue;
                if (badge.IsPresentationReady) hasReady = true;
                else hasWaiting = true;
            }
            if (!hasReady)
            {
                badgeDeadline?.Stop();
                return;
            }
            if (hasWaiting && !deadlineReached)
            {
                // 一件の遅延で列全体を空欄にし続けない。すでに準備できた分は期限にまとめて出す。
                badgeDeadline ??= new DispatcherTimer(MaxBadgeWait, DispatcherPriority.Background,
                    (_, _) => PublishBadges(deadlineReached: true), fastGrid.Dispatcher);
                badgeDeadline.Start();
                return;
            }
            badgeDeadline?.Stop();
            foreach (var badge in badges.Values)
                if (badge.IsPresentationReady && badge.Opacity == 0) badge.Opacity = 1;
        }

        private void ShowBadges()
        {
            clip = new RectangleGeometry();
            overlay = AddDetailsColumnOverlay(fastGrid, host, clip);
            fastGrid.LayoutUpdated += LayoutChanged;
            scroll.ScrollChanged += ScrollChanged;
            source.CollectionChanged += RowsChanged;
        }

        private void RemoveBadge(int row)
        {
            if (!badges.Remove(row, out var badge)) return;
            badge.PresentationReadyChanged -= BadgeReadyChanged;
            badge.Item = null;
            overlay!.Children.Remove(badge);
        }

        private void ClearBadges()
        {
            for (int row = firstDrawn; row < endDrawn; row++) RemoveBadge(row);
            firstDrawn = endDrawn = 0;
            badgeDeadline?.Stop();
            pendingBadgePublish?.Abort();
            pendingBadgePublish = null;
        }

        private void HideBadges()
        {
            if (overlay is null) return;
            fastGrid.LayoutUpdated -= LayoutChanged;
            scroll.ScrollChanged -= ScrollChanged;
            source.CollectionChanged -= RowsChanged;
            ClearBadges();
            host.Children.Remove(overlay);
            overlay = null;
            clip = null;
        }

        public void Dispose()
        {
            session.PropertyChanged -= SessionChanged;
            columns.SettingsApplied -= SessionChanged;
            HideBadges();
            pendingColumns?.Abort();
            pendingUpdate?.Abort();
            pendingColumns = null;
            pendingUpdate = null;
        }
    }
}
#endif
