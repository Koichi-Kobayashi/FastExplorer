namespace FastExplorer.Controls;

public sealed class DeferredSideTabStrip : SideTabStrip
{
    public DeferredSideTabStrip() : base(deferContent: true) { }
}
