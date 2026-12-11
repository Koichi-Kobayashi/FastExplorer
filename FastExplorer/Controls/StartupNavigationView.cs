using System.Windows;
using System.Windows.Input;
using System.Windows.Navigation;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls;

/// <summary>Applies the restored pane state before the first layout, without animating startup.</summary>
public sealed class StartupNavigationView : NavigationView
{
    private NavigationViewContentPresenter? _initialPresenter;
    private bool _initialNavigationCompleted;
    internal object? CurrentContent => NavigationViewContentPresenter?.Content;

    public StartupNavigationView()
    {
        SetResourceReference(StyleProperty, typeof(NavigationView));
    }

    internal bool NavigateBeforeFirstLayout(Type pageType)
    {
        ApplyTemplate();
        return NavigationViewContentPresenter != null && Navigate(pageType);
    }

    public override void OnApplyTemplate()
    {
        if (_initialPresenter != null)
        {
            _initialPresenter.Navigated -= OnInitialContentNavigated;
            _initialPresenter = null;
        }

        base.OnApplyTemplate();

        if (!_initialNavigationCompleted && NavigationViewContentPresenter is { } presenter)
        {
            _initialPresenter = presenter;
            presenter.SetCurrentValue(Wpf.Ui.Controls.NavigationViewContentPresenter.TransitionDurationProperty, 0);
            presenter.Navigated += OnInitialContentNavigated;
        }

        // WPF-UI starts a storyboard even for its initial visual state. Establish
        // that state now and finish its timeline before the pane can be rendered.
        if (Template.FindName("PaneGrid", this) is not FrameworkElement pane ||
            pane.Parent is not FrameworkElement root)
            return;

        VisualStateManager.GoToState(this, IsPaneOpen ? "PaneOpen" : "PaneCompact", false);
        foreach (VisualStateGroup group in VisualStateManager.GetVisualStateGroups(root))
        {
            if (group.Name == "PaneStates")
                group.CurrentState?.Storyboard?.SkipToFill(root);
        }
    }

    private void OnInitialContentNavigated(object sender, NavigationEventArgs e)
    {
        if (e.Content == null || sender is not NavigationViewContentPresenter presenter) return;

        // WPF-UI's handler runs first. Restore the configured duration for the next page.
        presenter.Navigated -= OnInitialContentNavigated;
        _initialPresenter = null;
        _initialNavigationCompleted = true;
        presenter.SetCurrentValue(Wpf.Ui.Controls.NavigationViewContentPresenter.TransitionDurationProperty, TransitionDuration);
    }

    protected override void OnToggleButtonClick(object sender, RoutedEventArgs e)
    {
        base.OnToggleButtonClick(sender, e);

        // WPF-UI also invokes this for a click on the pane background, which
        // cannot receive focus itself. The toggle stays visible in both states.
        ToggleButton?.Focus();
    }

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        base.OnPreviewKeyDown(e);

        if (e.Handled || ToggleButton?.IsKeyboardFocused != true ||
            Keyboard.Modifiers != ModifierKeys.None || e.Key is not (Key.Left or Key.Right))
            return;

        SetCurrentValue(IsPaneOpenProperty, e.Key == Key.Right);
        e.Handled = true;
    }
}
