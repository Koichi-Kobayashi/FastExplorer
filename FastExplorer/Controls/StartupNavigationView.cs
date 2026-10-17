using System.Windows;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls;

/// <summary>Applies the restored pane state before the first layout, without animating startup.</summary>
public sealed class StartupNavigationView : NavigationView
{
    public StartupNavigationView()
    {
        SetResourceReference(StyleProperty, typeof(NavigationView));
    }

    public override void OnApplyTemplate()
    {
        base.OnApplyTemplate();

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
}
