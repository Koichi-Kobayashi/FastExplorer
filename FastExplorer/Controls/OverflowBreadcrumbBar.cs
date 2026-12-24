using System.Collections;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using FastExplorer.Helpers.Converter;

namespace FastExplorer.Controls;

/// <summary>ペイン内の利用可能幅に応じて再計測するパンくず。移動は既存Commandに委譲する。</summary>
public sealed class OverflowBreadcrumbBar : Panel
{
    public static readonly DependencyProperty ItemsSourceProperty = DependencyProperty.Register(
        nameof(ItemsSource), typeof(IEnumerable), typeof(OverflowBreadcrumbBar),
        new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsMeasure, OnItemsSourceChanged));
    public static readonly DependencyProperty NavigationCommandProperty = DependencyProperty.Register(
        nameof(NavigationCommand), typeof(ICommand), typeof(OverflowBreadcrumbBar),
        new PropertyMetadata(null, (d, _) => { var bar = (OverflowBreadcrumbBar)d; bar.CloseMenus(); bar.InvalidateMeasure(); }));
    public static readonly DependencyProperty ItemButtonStyleProperty = DependencyProperty.Register(
        nameof(ItemButtonStyle), typeof(Style), typeof(OverflowBreadcrumbBar),
        new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsMeasure, OnStyleChanged));
    public static readonly DependencyProperty MaxItemWidthProperty = DependencyProperty.Register(
        nameof(MaxItemWidth), typeof(double), typeof(OverflowBreadcrumbBar),
        new FrameworkPropertyMetadata(180d, FrameworkPropertyMetadataOptions.AffectsMeasure), IsPositiveFinite);
    public static readonly DependencyProperty MaxCurrentWidthProperty = DependencyProperty.Register(
        nameof(MaxCurrentWidth), typeof(double), typeof(OverflowBreadcrumbBar),
        new FrameworkPropertyMetadata(320d, FrameworkPropertyMetadataOptions.AffectsMeasure), IsPositiveFinite);

    public IEnumerable? ItemsSource { get => (IEnumerable?)GetValue(ItemsSourceProperty); set => SetValue(ItemsSourceProperty, value); }
    public ICommand? NavigationCommand { get => (ICommand?)GetValue(NavigationCommandProperty); set => SetValue(NavigationCommandProperty, value); }
    public event RoutedEventHandler? EditPathRequested;
    public Style? ItemButtonStyle { get => (Style?)GetValue(ItemButtonStyleProperty); set => SetValue(ItemButtonStyleProperty, value); }
    public double MaxItemWidth { get => (double)GetValue(MaxItemWidthProperty); set => SetValue(MaxItemWidthProperty, value); }
    public double MaxCurrentWidth { get => (double)GetValue(MaxCurrentWidthProperty); set => SetValue(MaxCurrentWidthProperty, value); }

    private readonly List<BreadcrumbItem> _items = new();
    private readonly List<Button> _buttons = new();
    private readonly List<TextBlock> _separators = new();
    private readonly Button _overflow;
    private IReadOnlyList<BreadcrumbLayout.Entry> _layout = Array.Empty<BreadcrumbLayout.Entry>();
    private bool _listening;
    internal IReadOnlyList<BreadcrumbItem> FullItems => _items;
    internal IReadOnlyList<BreadcrumbItem> VisibleItems { get; private set; } = Array.Empty<BreadcrumbItem>();
    internal IReadOnlyList<BreadcrumbItem> OverflowItems { get; private set; } = Array.Empty<BreadcrumbItem>();

    public OverflowBreadcrumbBar()
    {
        Background = System.Windows.Media.Brushes.Transparent;
        ClipToBounds = true;
        _overflow = MakeButton();
        _overflow.Content = MakeText("…");
        AutomationProperties.SetName(_overflow, "…");
        _overflow.Click += (_, _) => OpenOverflowMenu();
        Children.Add(_overflow);
        Loaded += (_, _) =>
        {
            // ItemsSource は初回の計測より前にボタンを生成済み。非表示中に変わった場合だけ作り直す。
            SynchronizeItems();
            Subscribe();
        };
        Unloaded += (_, _) => { Unsubscribe(); CloseMenus(); };
        SizeChanged += (_, e) => { if (e.WidthChanged) InvalidateMeasure(); };
    }

    private static bool IsPositiveFinite(object value) => value is double number && double.IsFinite(number) && number > 0;
    private static void OnItemsSourceChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
    {
        var bar = (OverflowBreadcrumbBar)d;
        bool listening = bar._listening || bar.IsLoaded;
        bar.Unsubscribe(e.OldValue as INotifyCollectionChanged);
        bar.Rebuild();
        if (listening) bar.Subscribe();
    }
    private static void OnStyleChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
    {
        var bar = (OverflowBreadcrumbBar)d;
        foreach (var button in bar._buttons.Append(bar._overflow)) button.Style = (Style?)e.NewValue;
    }
    private void Subscribe()
    {
        if (_listening) return;
        if (ItemsSource is INotifyCollectionChanged collection) collection.CollectionChanged += OnCollectionChanged;
        foreach (var item in _items) item.PropertyChanged += OnItemChanged;
        _listening = true;
    }
    private void Unsubscribe(INotifyCollectionChanged? oldCollection = null)
    {
        if (!_listening) return;
        var collection = oldCollection ?? ItemsSource as INotifyCollectionChanged;
        if (collection != null) collection.CollectionChanged -= OnCollectionChanged;
        foreach (var item in _items) item.PropertyChanged -= OnItemChanged;
        _listening = false;
    }
    private void OnCollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        Unsubscribe(); Rebuild(); Subscribe();
    }
    private void OnItemChanged(object? sender, PropertyChangedEventArgs e)
    {
        CloseMenus(); InvalidateMeasure();
    }
    private void SynchronizeItems()
    {
        if (ItemsSource == null ? _items.Count != 0 : !ItemsSource.OfType<BreadcrumbItem>().SequenceEqual(_items))
            Rebuild();
    }
    private void Rebuild()
    {
        CloseMenus();
        var next = ItemsSource?.OfType<BreadcrumbItem>().ToList() ?? [];
        // 末尾は編集ボタン。両方で移動ボタンのままの共通階層だけを残す。
        int shared = 0;
        while (shared < Math.Min(_items.Count, next.Count) - 1 && _items[shared].Path == next[shared].Path)
        {
            // パスが同じでも変換元のインスタンスや表示名は変わり得る。
            if (!ReferenceEquals(_items[shared], next[shared]))
                BindItem(_buttons[shared], next[shared]);
            shared++;
        }
        int removed = _items.Count - shared;
        if (removed > 0)
        {
            Children.RemoveRange(2 * shared, 2 * removed);
            _buttons.RemoveRange(shared, removed);
            _separators.RemoveRange(shared, removed);
        }
        _items.Clear();
        _items.AddRange(next);
        for (int i = shared; i < _items.Count; i++)
        {
            var item = _items[i];
            bool isCurrent = i == _items.Count - 1;
            var button = MakeButton();
            var text = MakeText(string.Empty);
            if (isCurrent) text.FontWeight = FontWeights.SemiBold;
            button.Content = text;
            if (isCurrent) button.Click += (_, _) => EditPathRequested?.Invoke(this, new RoutedEventArgs());
            else button.SetBinding(Button.CommandProperty, new Binding(nameof(NavigationCommand)) { Source = this });
            BindItem(button, item);
            _buttons.Add(button); Children.Insert(i * 2, button);
            var separator = MakeText(">");
            separator.Margin = new Thickness(4, 0, 4, 0);
            separator.SetResourceReference(TextBlock.ForegroundProperty, "TextFillColorSecondaryBrush");
            _separators.Add(separator); Children.Insert(i * 2 + 1, separator);
        }
        InvalidateMeasure();
    }
    private static void BindItem(Button button, BreadcrumbItem item)
    {
        ((TextBlock)button.Content).SetBinding(TextBlock.TextProperty, new Binding(nameof(BreadcrumbItem.Name)) { Source = item });
        button.SetBinding(Button.CommandParameterProperty, new Binding(nameof(BreadcrumbItem.Path)) { Source = item });
        button.SetBinding(ToolTipProperty, new Binding(nameof(BreadcrumbItem.Path)) { Source = item });
        button.SetBinding(AutomationProperties.NameProperty, new Binding(nameof(BreadcrumbItem.Name)) { Source = item });
    }
    private Button MakeButton() => new()
    {
        Style = ItemButtonStyle, CommandTarget = this, Margin = new Thickness(2, 0, 2, 0), Padding = new Thickness(4, 2, 4, 2),
        Cursor = Cursors.Hand, VerticalAlignment = VerticalAlignment.Center, MinWidth = 0
    };
    private static TextBlock MakeText(string value)
    {
        var text = new TextBlock { Text = value, TextTrimming = TextTrimming.CharacterEllipsis, VerticalAlignment = VerticalAlignment.Center };
        text.SetResourceReference(TextBlock.ForegroundProperty, "TextFillColorPrimaryBrush");
        return text;
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        var widths = new List<double>(_buttons.Count);
        foreach (var (button, index) in _buttons.Select((button, index) => (button, index)))
        {
            button.Margin = new Thickness(2, 0, 2, 0);
            button.MaxWidth = index == _buttons.Count - 1 ? MaxCurrentWidth : MaxItemWidth;
            button.Measure(new Size(double.PositiveInfinity, availableSize.Height));
            widths.Add(button.DesiredSize.Width);
        }
        _overflow.Measure(new Size(double.PositiveInfinity, availableSize.Height));
        double separatorWidth = 0;
        foreach (var separator in _separators)
        {
            separator.Measure(new Size(double.PositiveInfinity, availableSize.Height));
            separatorWidth = Math.Max(separatorWidth, separator.DesiredSize.Width);
        }
        _layout = BreadcrumbLayout.Calculate(availableSize.Width, widths, separatorWidth, _overflow.DesiredSize.Width);
        var indices = _layout.Where(entry => entry.Index >= 0).Select(entry => entry.Index).ToHashSet();
        VisibleItems = _items.Where((_, i) => indices.Contains(i)).ToArray();
        var omitted = _items.Where((_, i) => !indices.Contains(i)).ToArray();
        if (!OverflowItems.SequenceEqual(omitted)) CloseMenus();
        OverflowItems = omitted;
        _overflow.ToolTip = string.Join(Environment.NewLine, OverflowItems.Select(item => item.Name));
        for (int i = 0; i < _buttons.Count; i++)
        {
            _buttons[i].Visibility = indices.Contains(i) ? Visibility.Visible : Visibility.Hidden;
        }
        _overflow.Visibility = _layout.Any(entry => entry.Index == -1) ? Visibility.Visible : Visibility.Hidden;
        for (int i = 0; i < _separators.Count; i++)
            _separators[i].Visibility = i < _layout.Count - 1 ? Visibility.Visible : Visibility.Hidden;

        double height = 0;
        foreach (var entry in _layout)
        {
            var button = entry.Index < 0 ? _overflow : _buttons[entry.Index];
            if (entry.Width < 4) button.Margin = new Thickness(0);
            button.Measure(new Size(entry.Width, availableSize.Height));
            height = Math.Max(height, button.DesiredSize.Height);
        }
        // 極端に狭い場合も省略された上位階層へ到達できる。
        if (_buttons.Count > 0)
        {
            var current = _buttons[^1];
            if (_overflow.Visibility != Visibility.Visible && OverflowItems.Count > 0)
                current.ContextMenu ??= MakeOverflowMenu();
            else if (current.ContextMenu != null)
            {
                current.ContextMenu.IsOpen = false;
                current.ContextMenu = null;
            }
        }
        return new Size(_layout.Sum(entry => entry.Width) + separatorWidth * Math.Max(0, _layout.Count - 1), height);
    }
    protected override Size ArrangeOverride(Size finalSize)
    {
        double x = 0;
        for (int i = 0; i < _layout.Count; i++)
        {
            if (i > 0)
            {
                var separator = _separators[i - 1];
                separator.Arrange(new Rect(x, 0, separator.DesiredSize.Width, finalSize.Height));
                x += separator.DesiredSize.Width;
            }
            var entry = _layout[i];
            var button = entry.Index < 0 ? _overflow : _buttons[entry.Index];
            button.Arrange(new Rect(x, 0, entry.Width, finalSize.Height));
            x += entry.Width;
        }
        return finalSize;
    }
    private ContextMenu MakeOverflowMenu()
    {
        var menu = new ContextMenu();
        foreach (var item in OverflowItems)
            menu.Items.Add(new MenuItem { Header = new TextBlock { Text = item.Name }, ToolTip = item.Path,
                Command = NavigationCommand, CommandParameter = item.Path, CommandTarget = this });
        return menu;
    }
    private void OpenOverflowMenu()
    {
        if (OverflowItems.Count == 0) return;
        _overflow.ContextMenu = MakeOverflowMenu();
        _overflow.ContextMenu.PlacementTarget = _overflow;
        _overflow.ContextMenu.IsOpen = true;
    }
    private void CloseMenus()
    {
        foreach (var button in _buttons.Append(_overflow))
            if (button.ContextMenu != null) { button.ContextMenu.IsOpen = false; button.ContextMenu = null; }
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonDown(e);
        // Only the panel's own trailing background is an edit target.
        double right = _layout.Sum(entry => entry.Width) +
            _separators.Take(Math.Max(0, _layout.Count - 1)).Sum(s => s.DesiredSize.Width);
        if (ReferenceEquals(e.OriginalSource, this) && e.GetPosition(this).X >= right)
        {
            EditPathRequested?.Invoke(this, new RoutedEventArgs());
            e.Handled = true;
        }
    }
}
