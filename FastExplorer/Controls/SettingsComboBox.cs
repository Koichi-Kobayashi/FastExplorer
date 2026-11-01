using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;

namespace FastExplorer.Controls;

/// <summary>Preserves ComboBox accessibility without advertising an invalid Scroll provider.</summary>
public class SettingsComboBox : ComboBox
{
    public SettingsComboBox() => SetResourceReference(StyleProperty, typeof(ComboBox));

    protected override AutomationPeer OnCreateAutomationPeer() => new SettingsComboBoxAutomationPeer(this);

    private sealed class SettingsComboBoxAutomationPeer(SettingsComboBox owner) : ComboBoxAutomationPeer(owner)
    {
        public override object? GetPattern(PatternInterface pattern)
        {
            var provider = base.GetPattern(pattern);
            // WPF returns the ComboBox peer itself for Scroll while collapsed,
            // although ComboBoxAutomationPeer does not implement IScrollProvider.
            // Keep the actual scroll peer when the popup is open, and all other patterns.
            return pattern == PatternInterface.Scroll && provider is not IScrollProvider ? null : provider;
        }
    }
}
