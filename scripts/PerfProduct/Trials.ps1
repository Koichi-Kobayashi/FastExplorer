# These branches exist only in the isolated lab process. All other builds run without them.
PatchCopy 'Services/FileSystemService.cs' 'BufferSize = 16 * 1024' 'BufferSize = (Audit.Mode=="64k"?64:16) * 1024'
PatchCopy $vm 'if (IsHomePage)
                {
                    RequestHomeWidgetsRefresh();' 'if (IsHomePage && Audit.Mode!="noHome")
                {
                    RequestHomeWidgetsRefresh();'
PatchCopy 'ViewModels/Pages/ExplorerPageViewModel.ContextMenu.cs' 'var tab = CreateTabInternal(path);' '
        var tab = CreateTabInternal(path);
        if(Audit.Mode=="light")tab.ViewModel.IsHomePage=false;'
PatchCopy 'Views/Pages/ExplorerPage.FastDataGrid.cs' 'var result = new FastGrid' 'Audit.Mark("gridCreated"); var result = new FastGrid'
PatchCopy 'Services/WindowSettingsService.cs' 'var json = JsonSerializer.Serialize(_settings, options);' 'Audit.Mark("json"); var json = JsonSerializer.Serialize(_settings, options); Audit.Mark("write");'
PatchCopy 'Services/WindowSettingsService.cs' 'File.Move(tempPath, _settingsFilePath, overwrite: true);' 'File.Move(tempPath, _settingsFilePath, overwrite: true); Audit.Mark("savedFile");'
PatchCopy Audit.cs 'if(suite=="Watch"){' ((Get-Content "$PSScriptRoot/Trial.cs.txt" -Raw)+' if(suite=="Watch"){')
