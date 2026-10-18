# OneDriveアカウントと保存先の検出・重複排除・アクセス失敗の回帰テスト

Run on Windows with the .NET 10 SDK:

```powershell
dotnet run --project Tests/OneDriveRegression/OneDriveRegression.csproj
```

The production detection helper is compiled directly. Simulated environment,
account settings and directory access cover Personal/Business, multiple accounts,
custom locations, duplicate normalization, absent and invalid paths, stale process
environment, and access failures. Tests do not change environment variables or the registry.

Manual UI verification on a PC signed into OneDrive:

- Confirm each existing root appears once in the Cloud Drives group with the existing cloud icon.
- In Top and Side tab modes, click a OneDrive entry and confirm the current tab opens it.
- In split pane mode, activate each pane in turn and confirm only that pane navigates.
- Check back/forward, breadcrumbs and the status bar after navigation.
- Check Light/Dark themes and the existing Home, Pinned, Drives, Tags and other cloud entries.

Detection runs at application startup; restart after changing OneDrive account settings.
Only Personal and Business-number account roots are read under the current user's
`Software\Microsoft\OneDrive\Accounts`. SharePoint library mount caches are not enumerated.
