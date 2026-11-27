using System.Windows;
using System.Windows.Controls;
using FluentWindow = Wpf.Ui.Controls.FluentWindow;
using TitleBar = Wpf.Ui.Controls.TitleBar;

namespace FastExplorer.Helpers;

/// <summary>Native modality blocks file commands without disabling WPF title-bar buttons.</summary>
internal sealed class StoreUpdateProgressDialog : FluentWindow
{
    private readonly TextBlock _status = new() { TextWrapping = TextWrapping.Wrap };
    private readonly ProgressBar _progress = new() { IsIndeterminate = true, Height = 6, Margin = new Thickness(0, 16, 0, 16) };
    private readonly Button _cancel;

    internal StoreUpdateProgressDialog(Window? owner, string title, string cancel)
    {
        Owner = owner;
        Title = title;
        Width = 460;
        MinHeight = 0;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ExtendsContentIntoTitleBar = true;
        WindowStartupLocation = owner == null ? WindowStartupLocation.CenterScreen : WindowStartupLocation.CenterOwner;
        ShowInTaskbar = false;
        var titleBar = new TitleBar { Title = title, ShowMinimize = false, ShowMaximize = false, ForceShutdown = false };
        titleBar.SetResourceReference(StyleProperty, "DialogTitleBarStyle");
        DockPanel.SetDock(titleBar, Dock.Top);
        _cancel = new Button { Content = cancel, HorizontalAlignment = HorizontalAlignment.Right, MinWidth = 90, Padding = new Thickness(12, 5, 12, 5) };
        var panel = new StackPanel { Margin = new Thickness(24) };
        panel.Children.Add(_status);
        panel.Children.Add(_progress);
        var footer = new Border
        {
            Margin = new Thickness(-24, 0, -24, -24),
            Padding = new Thickness(24, 12, 24, 24),
            Child = _cancel
        };
        footer.SetResourceReference(StyleProperty, "DialogFooterStyle");
        panel.Children.Add(footer);
        var layout = new DockPanel { Children = { titleBar, panel } };
        layout.SetResourceReference(Panel.BackgroundProperty, "ApplicationBackgroundBrush");
        Content = layout;
        SetResourceReference(ForegroundProperty, "TextFillColorPrimaryBrush");
    }

    internal Task<T> RunAsync<T>(Func<Action<string>, CancellationToken, Task<T>> work)
    {
        using var cancellation = new CancellationTokenSource();
        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        bool finished = false;
        _cancel.Click += (_, _) => cancellation.Cancel();
        Closing += (_, e) =>
        {
            if (finished) return;
            e.Cancel = true;
            cancellation.Cancel();
        };
        Loaded += async (_, _) =>
        {
            try { completion.TrySetResult(await work(text => _status.Text = text, cancellation.Token)); }
            catch (OperationCanceledException) { completion.TrySetCanceled(); }
            catch (Exception ex) { completion.TrySetException(ex); }
            finally { finished = true; Close(); }
        };
        // ShowDialog disables native input on the thread's other windows. Setting
        // Window.IsEnabled=false instead breaks Wpf.Ui's non-client button hooks.
        ShowDialog();
        return completion.Task;
    }

    internal void ReportProgress(double progress)
    {
        _progress.IsIndeterminate = false;
        _progress.Value = Math.Clamp(progress * 100, 0, 100);
    }
}
