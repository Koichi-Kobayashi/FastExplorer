#if FASTDATAGRID_TRIAL
using System.Collections.Specialized;
using System.ComponentModel;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using FastDataGrid;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using TrialGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private sealed class TrialCloudStatus : IDisposable
    {
        private const string ColumnId = "CloudStatus";
        private const double CellPadding = 8;
        private static readonly TimeSpan MaxBadgeWait = TimeSpan.FromMilliseconds(300);
        private readonly TrialGrid trial;
        private readonly Grid host;
        private readonly IndexedFileView source;
        private readonly ExplorerViewModel model;
        private readonly WindowSettingsService? settings;
        private readonly CloudStatusSession session;
        private readonly ScrollViewer scroll;
        private readonly FastDataGridImageColumn column = new()
        {
            AutomationId = ColumnId, Header = LocalizationHelper.GetString(ColumnId, "状態"),
            Width = 56, CanUserSort = false, CanStartMarqueeSelection = true,
            ValueSelector = _ => null
        };
        private readonly Dictionary<int, CloudStatusImage> badges = new();
        private Canvas? overlay;
        private RectangleGeometry? clip;
        private DispatcherOperation? pendingColumns;
        private DispatcherOperation? pendingUpdate;
        private DispatcherOperation? pendingBadgePublish;
        private DispatcherTimer? badgeDeadline;
        private bool showColumn = true;
        private int firstDrawn, endDrawn;

        internal TrialCloudStatus(TrialGrid trial, Grid host, IndexedFileView source,
            ExplorerViewModel model, WindowSettingsService? settings)
        {
            this.trial = trial;
            this.host = host;
            this.source = source;
            this.model = model;
            this.settings = settings;
            scroll = (ScrollViewer)trial.Child;
            session = model.CloudStatus;
            session.PropertyChanged += SessionChanged;
            if (settings is not null) settings.DetailsColumnsChanged += SettingsChanged;
            ReadSettings();
            ApplyColumnLayout();
        }

        private void ReadSettings()
        {
            if (settings?.GetDetailsColumns().FirstOrDefault(setting => setting.Id == ColumnId) is not { } saved)
                return;
            showColumn = saved.IsVisible;
            column.Width = saved.Width;
        }

        private void SessionChanged(object? sender, PropertyChangedEventArgs e) => QueueColumnLayout();
        private void SettingsChanged(object? sender, EventArgs e) { ReadSettings(); QueueColumnLayout(); }

        private void QueueColumnLayout() =>
            pendingColumns ??= trial.Dispatcher.InvokeAsync(ApplyColumnLayout, DispatcherPriority.DataBind);

        private void ApplyColumnLayout()
        {
            pendingColumns = null;
            var waiting = showColumn && session.IsResolvingEligibility;
            var hasStatus = showColumn && session.IsEligible;
            // 初回描画より前に列を確定し、初回のルート検出中だけ一覧の表示を待つ。
            if (!waiting)
            {
                if (hasStatus && !trial.Columns.Contains(column))
                {
                    int index = 0;
                    while (index < trial.Columns.Count && trial.Columns[index].AutomationId != "name") index++;
                    trial.Columns.Insert(Math.Min(index + 1, trial.Columns.Count), column);
                }
                else if (!hasStatus) trial.Columns.Remove(column);
            }
            trial.Visibility = waiting ? Visibility.Hidden : Visibility.Visible;
            if (!hasStatus || !session.IsActive) HideBadges();
            else QueueUpdate();
        }
        private void RowsChanged(object? sender, NotifyCollectionChangedEventArgs e) => QueueUpdate();
        private void LayoutChanged(object? sender, EventArgs e) => QueueUpdate();
        private void ScrollChanged(object sender, ScrollChangedEventArgs e) => QueueUpdate();

        private void QueueUpdate()
        {
            // セッションや列設定の通知が WPF のツリー走査中に届いても、子要素の変更は後で行う。
            pendingUpdate ??= trial.Dispatcher.InvokeAsync(Update, DispatcherPriority.Loaded);
        }

        private void Update()
        {
            pendingUpdate = null;
            if (!showColumn || !session.IsEligible || !session.IsActive)
            {
                HideBadges();
                return;
            }

            if (overlay is null) ShowBadges();
            int columnIndex = trial.Columns.IndexOf(column);
            var offset = trial.VerticalOffset;
            var rowHeight = trial.RowHeight;
            int first = (int)Math.Min(source.Count, Math.Floor(offset / rowHeight));
            int end = (int)Math.Min(source.Count, Math.Ceiling((offset + scroll.ViewportHeight) / rowHeight));
            if (first >= end || columnIndex < 0 || scroll.ViewportHeight <= 0)
            {
                ClearBadges();
                return;
            }

            var firstCell = trial.GetVisibleCellBounds(first, columnIndex);
            var lastCell = trial.GetVisibleCellBounds(end - 1, columnIndex);
            if (firstCell.IsEmpty || lastCell.IsEmpty)
            {
                ClearBadges();
                return;
            }

            var topLeft = trial.TranslatePoint(firstCell.TopLeft, overlay!);
            var bottomRight = trial.TranslatePoint(lastCell.BottomRight, overlay!);
            var bounds = new Rect(topLeft, bottomRight);
            if (clip!.Rect != bounds) clip.Rect = bounds;

            // セルが途中で切れても画像の位置をずらさず、表示領域の境界でクリップする。
            double clippedWidth = Math.Max(0, trial.HorizontalOffset - trial.Columns.Take(columnIndex).Sum(c => c.Width));
            double left = topLeft.X - clippedWidth + CellPadding;
            double top = topLeft.Y - (offset - first * rowHeight);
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
                Canvas.SetLeft(badge, left);
                Canvas.SetTop(badge, top + (row - first) * rowHeight + (rowHeight - iconSize) / 2);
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
            trial.Dispatcher.InvokeAsync(() =>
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
                    (_, _) => PublishBadges(deadlineReached: true), trial.Dispatcher);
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
            overlay = new Canvas { IsHitTestVisible = false, Clip = clip };
            Grid.SetRow(overlay, Grid.GetRow(trial));
            Grid.SetColumn(overlay, Grid.GetColumn(trial));
            Grid.SetRowSpan(overlay, Grid.GetRowSpan(trial));
            Grid.SetColumnSpan(overlay, Grid.GetColumnSpan(trial));
            host.Children.Insert(host.Children.IndexOf(trial) + 1, overlay);
            trial.LayoutUpdated += LayoutChanged;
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
            trial.LayoutUpdated -= LayoutChanged;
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
            if (settings is not null) settings.DetailsColumnsChanged -= SettingsChanged;
            HideBadges();
            pendingColumns?.Abort();
            pendingUpdate?.Abort();
            pendingColumns = null;
            pendingUpdate = null;
        }
    }
}
#endif
