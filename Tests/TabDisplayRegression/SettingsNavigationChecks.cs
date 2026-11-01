using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Windows;

internal static partial class Program
{
    private static void CheckSettingsNavigation(Application app, WindowSettingsService service)
    {
        ConfigurePageResources(app);
        var window = new SettingsWindow(new SettingsViewModel(service))
        {
            Left = -10000, Top = -10000, ShowInTaskbar = false, ShowActivated = false
        };
        var errors = new List<string>();
        EventHandler<FirstChanceExceptionEventArgs> capture = (_, e) =>
        {
            if (e.Exception is InvalidCastException && e.Exception.Message.Contains("IScrollProvider"))
                errors.Add(e.Exception.ToString());
        };
        AppDomain.CurrentDomain.FirstChanceException += capture;
        try
        {
            window.Show(); Pump();
            var navigation = (Wpf.Ui.Controls.NavigationView)window.FindName("SettingsNavigationView");
            var frame = (Frame)window.FindName("SettingsContentFrame");
            foreach (var tag in new[] { "General", "Appearance", "FileList", "ContextMenu", "General", "Appearance", "General" })
            {
                var item = navigation.MenuItems.OfType<Wpf.Ui.Controls.NavigationViewItem>().Single(i => Equals(i.Tag, tag));
                Invoke(item, "OnClick"); Pump();
                Assert(item.IsActive && navigation.MenuItems.OfType<Wpf.Ui.Controls.NavigationViewItem>().Count(i => i.IsActive) == 1,
                    "Settings navigation has one selected item: " + tag);
                var content = frame.Content;
                var changes = new List<bool>();
                var descriptor = System.ComponentModel.DependencyPropertyDescriptor.FromProperty(
                    Wpf.Ui.Controls.NavigationViewItem.IsActiveProperty, item.GetType());
                EventHandler changed = (_, _) => changes.Add(item.IsActive);
                descriptor.AddValueChanged(item, changed);
                try { Invoke(item, "OnClick"); Pump(); }
                finally { descriptor.RemoveValueChanged(item, changed); }
                Assert(changes.Count == 0, "Clicking the selected settings item never clears its highlight");
                Assert(ReferenceEquals(content, frame.Content), "Repeated settings click preserves the current page");
                foreach (var combo in Descendants<ComboBox>((DependencyObject)frame.Content))
                {
                    combo.ApplyTemplate();
                    var peer = UIElementAutomationPeer.CreatePeerForElement(combo)!;
                    var wrap = typeof(AutomationPeer).GetMethod("ProviderFromPeer", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!;
                    var provider = (IRawElementProviderSimple)wrap.Invoke(peer, [peer])!;
                    for (int request = 0; request < 5; request++)
                    {
                        provider.GetPatternProvider(ScrollPatternIdentifiers.Pattern.Id);
                        provider.GetPropertyValue(ScrollPatternIdentifiers.VerticallyScrollableProperty.Id);
                    }
                    Assert(peer.GetPattern(PatternInterface.ExpandCollapse) is IExpandCollapseProvider,
                        "ComboBox keeps accessible expand/collapse");
                    Assert(peer.GetPattern(PatternInterface.Selection) is ISelectionProvider,
                        "ComboBox keeps accessible selection");
                    Assert(peer.GetPattern(PatternInterface.Scroll) is null, "Closed ComboBox exposes no invalid scroll provider");
                    var expanded = (IExpandCollapseProvider)peer.GetPattern(PatternInterface.ExpandCollapse)!;
                    expanded.Expand(); Pump();
                    Assert(combo.IsDropDownOpen, "ComboBox opens through UI Automation");
                    var scroll = peer.GetPattern(PatternInterface.Scroll);
                    Assert(scroll is null or IScrollProvider, "Open ComboBox returns a valid scroll provider");
                    provider.GetPatternProvider(ScrollPatternIdentifiers.Pattern.Id);
                    expanded.Collapse(); Pump();
                    Assert(!combo.IsDropDownOpen, "ComboBox closes through UI Automation");
                }
            }
            Assert(errors.Count == 0, "Settings navigation must not throw IScrollProvider casts: " + string.Join("\n", errors.Take(2)));
        }
        finally
        {
            window.Close(); Pump();
            AppDomain.CurrentDomain.FirstChanceException -= capture;
        }
    }
}
