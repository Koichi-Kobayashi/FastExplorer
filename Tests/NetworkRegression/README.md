# ネットワーク探索・UNC移動・キャッシュ・タイムアウトとキャンセルの回帰テスト

Run from the repository root:

```powershell
dotnet build Tests/NetworkRegression/NetworkRegression.csproj -m:1 -nr:false
dotnet run --project Tests/NetworkRegression/NetworkRegression.csproj --no-build
```

The WPF dispatcher tests use delayed providers to check STA execution, UI responsiveness, cancellation, timeout, stale results after Home/folder navigation, independent tab/pane view models, empty discovery, name ordering, counts, server address input, root/server history, refresh, virtual item guards, icons and UNC breadcrumbs. No SMB credentials or device is required for these checks.

A fresh (15-second) cache is also used immediately when another tab is still refreshing the same network location. F5 continues to wait for discovery and replaces the cached results on success. This improves reopening a recently visited location; it does not shorten Windows discovery on a first visit.

On 2026-10-17, the controlled refresh test exceeded its 300 ms wait before the change and returned cached results in 0 ms afterward while refresh was still pending. All 59 regression checks passed. These timings measure the injected provider scenario, not an actual network scan.

To additionally perform read-only enumeration on the actual Windows network:

```powershell
dotnet run --project Tests/NetworkRegression/NetworkRegression.csproj --no-build -- --probe
```

The probe prints discovered computers and the first computer's shares. Device availability, discovery configuration and credentials determine the result. A timeout is reported as a failure, not silently counted as a successful discovery.

Manual checks with a reachable NAS: open Network, double-click/Enter a computer, open a share and its subfolders, type the UNC share in the address bar, navigate Back/Forward through all three levels, refresh with Ctrl+R, use Home/End in both list modes, switch Top/Side tabs while loading, and use independent Split panes. Also check an offline server and denied share. These require the corresponding network environment.
