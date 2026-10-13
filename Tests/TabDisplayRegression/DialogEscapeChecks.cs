using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Models;
using Wpf.Ui.Controls;

internal static partial class Program
{
    private static void CheckDialogEscape()
    {
        var panel = new StackPanel();
        var text = new System.Windows.Controls.TextBox();
        var combo = new System.Windows.Controls.ComboBox(); combo.Items.Add("One");
        panel.Children.Add(text); panel.Children.Add(combo);
        var parent = new Window { Style = new Style(typeof(Window)), Content = panel, Width = 300, Height = 200,
            Left = -10000, Top = -10000, ShowInTaskbar = false, ShowActivated = false };
        int canceled = 0;
        var escape = typeof(ExplorerTab).Assembly.GetType("FastExplorer.Helpers.DialogEscape")!;
        escape.GetMethod("Attach", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, new object[] { parent, (Action)(() => canceled++) });
        try
        {
            parent.Show(); Pump();
            var source = PresentationSource.FromVisual(parent)!;
            void Escape(UIElement target)
            {
                target.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Escape) { RoutedEvent = Keyboard.PreviewKeyDownEvent });
                target.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Escape) { RoutedEvent = Keyboard.KeyDownEvent });
            }
            combo.IsDropDownOpen = true; Escape(combo);
            Assert(canceled == 0, "Open ComboBox has Escape priority over its window");
            combo.IsDropDownOpen = false; Escape(text);
            Assert(canceled == 1, "Plain text input allows Escape to close the parent");
            var popup = new Popup { Child = new System.Windows.Controls.TextBlock { Text = "Popup" }, PlacementTarget = text };
            panel.Children.Add(popup); Pump(); popup.IsOpen = true; Pump();
            Assert(popup.IsOpen, "Popup fixture is open before Escape");
            Escape(text);
            Assert(!popup.IsOpen && canceled == 1, $"Escape closes a Popup before its parent window (open={popup.IsOpen}, canceled={canceled}, combo={combo.IsDropDownOpen})");
            var child = new Window { Style = new Style(typeof(Window)), Owner = parent, Width = 100, Height = 100, Left = -10000, Top = -10000, ShowActivated = false };
            child.Show(); Escape(text);
            Assert(canceled == 1, "An owned child dialog prevents parent cancellation");
            child.Close();
        }
        finally { parent.Close(); }
    }
}
