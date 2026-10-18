using System.Reflection;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static class ResidentTrayIdentityChecks
{
    internal static int Run(Application app, string root)
    {
        int checks = 0;
        void Check(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
        object Field(object value, string name) => value.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(value)!;
        void Pump()
        {
            var frame = new DispatcherFrame();
            app.Dispatcher.BeginInvoke(DispatcherPriority.Background, () => frame.Continue = false);
            Dispatcher.PushFrame(frame);
        }
        void Until(Func<bool> done)
        {
            var watch = Stopwatch.StartNew();
            while (!done())
            {
                if (watch.Elapsed.TotalSeconds > 10) throw new TimeoutException("Window identity did not update.");
                Pump(); Thread.Sleep(10);
            }
        }
        Window Create(string text)
        {
            return new Window
            {
                Style = new Style(typeof(Window)), Width = 600, Height = 400,
                Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false,
                Icon = new BitmapImage(new Uri("pack://application:,,,/FastExplorer;component/Assets/Icon/FastExplorer.ico")),
                Content = new Grid { Background = Brushes.LightGray, Children = { new TextBlock { Text = text, FontSize = 30, Margin = new Thickness(20) } } }
            };
        }

        var settingsA = new WindowSettingsService(System.IO.Path.Combine(root, "identity-a.json"));
        var settingsB = new WindowSettingsService(System.IO.Path.Combine(root, "identity-b.json"));
        settingsA.SetKeepRunningInBackground(true); settingsB.SetKeepRunningInBackground(true);
        string scope = "Regression." + Guid.NewGuid().ToString("N");
        using var registry = new WindowIdentityRegistry(scope);
        var a = Create("Documents window"); var b = Create("Downloads window");
        var borderA = WindowIdentity.Attach(a, (Grid)a.Content, settingsA, registry);
        Check(borderA.Visibility == Visibility.Collapsed, "A single window has no identification border.");
        var borderB = WindowIdentity.Attach(b, (Grid)b.Content, settingsB, registry);
        var summaryA = new ResidentTraySummary("Documents", @"C:\Users\Example\Documents", 3, false);
        var summaryB = new ResidentTraySummary("Downloads", @"C:\Users\Example\Downloads", 5, true);
        int descriptionReads = 0;
        using var serviceA = new ResidentWindowService(a, settingsA, _ => { }, _ => { }, describeWindow: () => { descriptionReads++; return summaryA; });
        using var serviceB = new ResidentWindowService(b, settingsB, _ => { }, _ => { }, describeWindow: () => summaryB);
        a.Closing += (_, e) => { if (serviceA.TryHide()) e.Cancel = true; };
        b.Closing += (_, e) => { if (serviceB.TryHide()) e.Cancel = true; };
        bool closedA = false, closedB = false;
        a.Closed += (_, _) => closedA = true; b.Closed += (_, _) => closedB = true;
        try
        {
            a.Show(); b.Show(); Pump();
            Until(() => borderA.Visibility == Visibility.Visible);
            Check(borderB.Visibility == Visibility.Visible && !borderA.IsHitTestVisible, "Both windows gain borders without intercepting input.");
            Check(ReferenceEquals(borderA.BorderBrush, WindowIdentity.BrushFor(a)) && borderA.BorderBrush != borderB.BorderBrush, "Each window keeps its own stable identification brush.");
            settingsA.SetShowWindowBorder(false);
            Check(borderA.Visibility == Visibility.Collapsed && borderB.Visibility == Visibility.Visible, "The border preference updates the intended window immediately.");
            Check(!new WindowSettingsService(System.IO.Path.Combine(root, "identity-a.json")).GetSettings().ShowWindowBorder, "The border preference persists in JSON.");
            var settingsVm = new SettingsViewModel(settingsA);
            var appearance = new FastExplorer.Views.Pages.SettingsPage.AppearanceSettingsPage(settingsVm);
            var toggle = (System.Windows.Controls.Primitives.ToggleButton)appearance.FindName("ShowWindowBorderToggle");
            toggle.IsChecked = true; Pump();
            Check(settingsVm.ShowWindowBorder && borderA.Visibility == Visibility.Visible, "The actual Appearance toggle updates the stored preference and live border.");

            a.Close(); b.Close();
            var trayA = Field(serviceA, "_tray"); var trayB = Field(serviceB, "_tray");
            string tooltipA = (string)Field(trayA, "_icon").GetType().GetProperty("TooltipText")!.GetValue(Field(trayA, "_icon"))!;
            string tooltipB = (string)Field(trayB, "_icon").GetType().GetProperty("TooltipText")!.GetValue(Field(trayB, "_icon"))!;
            Check(tooltipA.Contains("Documents") && tooltipA.Contains("3") && tooltipB.Contains("Downloads") && tooltipB.Contains("5"), "Tray tooltips identify each window by path and tab count.");
            var imageA = (Image)Field(trayA, "_previewImage"); var imageB = (Image)Field(trayB, "_previewImage");
            var firstPreview = imageA.Source;
            Check(firstPreview is BitmapSource { IsFrozen: true, PixelWidth: <= 320, PixelHeight: <= 200 } && imageB.Source is BitmapSource, "Both hidden windows retain bounded frozen thumbnails.");
            Check(((TextBlock)Field(trayB, "_details")).Text.Contains("5"), "The preview menu includes the correct tab count.");
            Check(ReferenceEquals(((Border)imageA.Parent).BorderBrush, borderA.BorderBrush), "The preview border and actual window use exactly the same identification color.");

            void CheckMenuUsesCache(string state)
            {
                var menu = (ContextMenu)Field(trayA, "_menu");
                var snapshot = imageA.Source;
                int reads = descriptionReads;
                menu.Placement = System.Windows.Controls.Primitives.PlacementMode.AbsolutePoint;
                menu.HorizontalOffset = -10000; menu.VerticalOffset = -10000;
                var watch = Stopwatch.StartNew();
                try
                {
                    menu.IsOpen = true; Pump();
                    Check(menu.IsOpen && ReferenceEquals(snapshot, imageA.Source) && descriptionReads == reads,
                        $"Opening the {state} window's real tray menu reuses its snapshot and description without recomputing them.");
                    Console.WriteLine($"TRAY MENU ({state}): {watch.ElapsedMilliseconds} ms; cached preview and description retained.");
                }
                finally { menu.IsOpen = false; Pump(); }
            }
            CheckMenuUsesCache("hidden");

            serviceA.Restore(); Pump();
            CheckMenuUsesCache("visible");
            summaryA = summaryA with { Title = "Updated", Path = @"D:\Updated", TabCount = 7 };
            ((TextBlock)((Grid)a.Content).Children[0]).Text = "Updated window";
            Pump(); a.Close();
            Check(imageA.Source != firstPreview && ((TextBlock)Field(trayA, "_path")).Text == @"D:\Updated", "Hiding again refreshes the screenshot and description.");
            ((MenuItem)Field(trayB, "_exit")).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
            Check(closedB && !closedA && serviceA.IsResident, "Exit affects only the window belonging to the selected tray icon.");
            Until(() => borderA.Visibility == Visibility.Collapsed);
            Check(registry.TryGetCount(out int singleCount) && singleCount == 1, "A tray-resident window is counted and the last remaining window loses its border.");
            ((MenuItem)Field(trayA, "_open")).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
            Check(a.IsVisible && !closedA, "The matching tray action restores the same window.");

            var start = new ProcessStartInfo(Environment.ProcessPath!)
            {
                UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, RedirectStandardInput = true, RedirectStandardError = true
            };
            if (string.Equals(System.IO.Path.GetFileNameWithoutExtension(Environment.ProcessPath), "dotnet", StringComparison.OrdinalIgnoreCase))
                start.ArgumentList.Add(Assembly.GetExecutingAssembly().Location);
            start.ArgumentList.Add("--identity-client"); start.ArgumentList.Add(scope);
            using var child = Process.Start(start)!;
            try
            {
                var line = child.StandardOutput.ReadLineAsync();
                Until(() => line.IsCompleted);
                int childSlot = int.Parse(line.GetAwaiter().GetResult()!);
                Until(() => borderA.Visibility == Visibility.Visible);
                using var local = registry.Register()!;
                Check(childSlot != local.Slot && registry.TryGetCount(out int multipleCount) && multipleCount == 3,
                    "An independent process receives an unused color slot and joins the shared count.");
                var stableBrush = WindowIdentity.BrushFor(a);
                local.Dispose();
                child.StandardInput.WriteLine(); child.StandardInput.Flush();
                Check(child.WaitForExit(10000), "The independent test process exits normally.");
                // 通常の補完タイマーは30秒。10秒以内の反映は通知経由でなければ成功しない。
                Until(() => borderA.Visibility == Visibility.Collapsed);
                Check(registry.TryGetCount(out int afterExit) && afterExit == 1 && ReferenceEquals(stableBrush, WindowIdentity.BrushFor(a)),
                    "Normal exit is broadcast without waiting for the recovery timer or changing the surviving color.");
            }
            finally { if (!child.HasExited) { child.Kill(); child.WaitForExit(10000); } }

            serviceA.RequestExit();
            var survivor = Create("Crash recovery");
            // 本番では30秒の補完間隔だけを短縮し、強制終了時の自動回収も検証する。
            var recoveryBorder = WindowIdentity.Attach(survivor, (Grid)survivor.Content, settingsA, registry, TimeSpan.FromMilliseconds(500));
            using var crashed = Process.Start(start)!;
            try
            {
                survivor.Show();
                var ready = crashed.StandardOutput.ReadLineAsync();
                Until(() => ready.IsCompleted);
                Check(int.TryParse(ready.GetAwaiter().GetResult(), out _), "The crash test process registers successfully.");
                Until(() => recoveryBorder.Visibility == Visibility.Visible);
                crashed.Kill(); Check(crashed.WaitForExit(10000), "The crash test process is forcibly terminated.");
                // 一覧を直接読んだり通知を送ったりせず、補完タイマーだけで1つに戻ることを確認。
                Until(() => recoveryBorder.Visibility == Visibility.Collapsed);
                Check(registry.TryGetCount(out int recovered) && recovered == 1, "The infrequent recovery sweep removes a crashed process automatically.");
            }
            finally
            {
                if (!crashed.HasExited) { crashed.Kill(); crashed.WaitForExit(10000); }
                survivor.Close();
            }
        }
        finally
        {
            serviceA.RequestExit(); serviceB.RequestExit();
            a.Content = null; b.Content = null;
        }
        return checks;
    }
}
