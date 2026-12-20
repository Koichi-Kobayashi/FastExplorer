using System.Windows;
using FastExplorer.Models;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls;

public sealed class ExplorerTabView : TabView
{
    public static readonly DependencyProperty DisplayModeProperty = DependencyProperty.Register(
        nameof(DisplayMode), typeof(TabDisplayMode), typeof(ExplorerTabView),
        new PropertyMetadata(TabDisplayMode.Top, (sender, _) => ((ExplorerTabView)sender).ApplyHeaderVisibility()));

    public ExplorerTabView() => SetResourceReference(StyleProperty, typeof(TabView));

    public TabDisplayMode DisplayMode
    {
        get => (TabDisplayMode)GetValue(DisplayModeProperty);
        set => SetValue(DisplayModeProperty, value);
    }

    public override void OnApplyTemplate()
    {
        base.OnApplyTemplate();

        // ペイン間の移動で一時的に選択が null になっても、共通の表示テンプレートは残す。
        // Content は TabControl が更新するので、閉じたタブをここで保持しない。
        if (ContentTemplate != null && GetTemplateChild("PART_SelectedContentHost") is System.Windows.Controls.ContentPresenter host)
            host.ContentTemplate = ContentTemplate;

        // サイドタブ起動時は、タブの内容を計測する前に上部タブの行を折りたたむ。
        // 選択内容の ContentPresenter は維持し、表示モードの変更でも作り直さない。
        ApplyHeaderVisibility();
    }

    private void ApplyHeaderVisibility()
    {
        var (row, outerRow) = SideTabStrip.FindOwnerHeaderRows(this);
        var visibility = DisplayMode == TabDisplayMode.Side ? Visibility.Collapsed : Visibility.Visible;
        if (row is not null) row.Visibility = visibility;
        if (outerRow is not null) outerRow.Visibility = visibility;
    }
}
