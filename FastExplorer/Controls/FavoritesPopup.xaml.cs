using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Threading;

namespace FastExplorer.Controls;

public partial class FavoritesPopup : Popup
{
    private readonly FavoriteService _favorites;
    private readonly Action<string> _open;
    private readonly Action<string> _openInNewTab;
    private ContextMenu? _actionsMenu;

    internal FavoritesPopup(FavoriteService favorites, Action<string> open, Action<string> openInNewTab)
    {
        _favorites = favorites;
        _open = open;
        _openInNewTab = openInNewTab;
        InitializeComponent();
        Opened += (_, _) => SearchBox.Focus();
        Closed += (_, _) =>
        {
            if (_actionsMenu != null) _actionsMenu.IsOpen = false;
            _actionsMenu = null;
            PlacementTarget = null;
            Results.ItemsSource = null;
        };
    }

    internal void ShowAt(FrameworkElement anchor)
    {
        if (IsOpen) return;

        SearchBox.Clear();
        RefreshResults();
        PlacementTarget = anchor;
        IsOpen = true;
    }

    private void SearchChanged(object sender, TextChangedEventArgs e)
    {
        if (IsOpen) RefreshResults();
    }

    private void RefreshResults(FavoriteItem? selected = null)
    {
        var favorites = _favorites.GetFavorites();
        var query = SearchBox.Text.Trim();
        var matches = favorites.Where(item =>
            item.DisplayName.Contains(query, StringComparison.OrdinalIgnoreCase) ||
            item.Path.Contains(query, StringComparison.OrdinalIgnoreCase))
            .OrderByDescending(item => item.IsPinned)
            .ToArray();
        var view = new ListCollectionView(matches);
        view.GroupDescriptions.Add(new PropertyGroupDescription(nameof(FavoriteItem.IsPinned)));
        Results.ItemsSource = view;
        Results.Visibility = matches.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        EmptyMessage.Visibility = matches.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
        if (matches.Length == 0)
            EmptyMessage.Text = LocalizationHelper.GetString(favorites.Count == 0 ? "NoFavorites" : "NoFavoriteMatches");
        int selectedIndex = Array.IndexOf(matches, selected);
        if (selectedIndex >= 0) FocusResult(selectedIndex);
    }

    private void FocusResult(int index)
    {
        Results.SelectedIndex = index;
        Results.ScrollIntoView(Results.SelectedItem);
        Results.UpdateLayout();
        (Results.ItemContainerGenerator.ContainerFromIndex(index) as ListBoxItem)?.Focus();
    }

    private void PopupKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            e.Handled = true;
            CloseAndRestoreFocus();
        }
        else if (e.Key == Key.Down && SearchBox.IsKeyboardFocusWithin && Results.HasItems)
        {
            e.Handled = true;
            FocusResult(Math.Max(0, Results.SelectedIndex));
        }
        else if (e.Key == Key.Enter && Keyboard.FocusedElement is not ButtonBase &&
            (Results.SelectedItem ?? (SearchBox.IsKeyboardFocusWithin && Results.HasItems ? Results.Items[0] : null)) is FavoriteItem favorite)
        {
            e.Handled = true;
            Open(favorite);
        }
    }

    private void PopupFocusChanged(object sender, DependencyPropertyChangedEventArgs e)
    {
        if (!IsOpen || e.NewValue is true) return;

        // Focus can move into the separate ContextMenu window during the same input event.
        _ = Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
        {
            if (IsOpen && !((UIElement)Child).IsKeyboardFocusWithin && _actionsMenu?.IsOpen != true)
                IsOpen = false;
        }));
    }

    private void CloseAndRestoreFocus()
    {
        var anchor = PlacementTarget;
        IsOpen = false;
        anchor?.Focus();
    }

    private void Open(FavoriteItem favorite, bool inNewTab = false)
    {
        CloseAndRestoreFocus();
        (inNewTab ? _openInNewTab : _open)(favorite.Path);
    }

    private void OpenClicked(object sender, MouseButtonEventArgs e)
    {
        if (sender is not FrameworkElement { DataContext: FavoriteItem favorite }) return;
        e.Handled = true;
        Open(favorite);
    }

    private void PinClicked(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement { DataContext: FavoriteItem favorite }) return;

        _favorites.SetPinned(favorite.Id, !favorite.IsPinned);
        SearchBox.Focus();
        RefreshResults(favorite);
    }

    private void ActionsClicked(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement { ContextMenu: { } menu } button) return;

        menu.PlacementTarget = button;
        menu.IsOpen = true;
    }

    private void ActionsOpened(object sender, RoutedEventArgs e)
    {
        if (sender is not ContextMenu { PlacementTarget: FrameworkElement button } menu) return;

        _actionsMenu = menu;
        menu.DataContext = button.DataContext;
    }

    private void OpenInNewTabClicked(object sender, RoutedEventArgs e)
    {
        if (sender is FrameworkElement { DataContext: FavoriteItem favorite })
            Open(favorite, inNewTab: true);
    }

    private void RemoveClicked(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement { DataContext: FavoriteItem favorite }) return;

        _favorites.RemoveFavorite(favorite.Id);
        SearchBox.Focus();
        RefreshResults();
    }
}
