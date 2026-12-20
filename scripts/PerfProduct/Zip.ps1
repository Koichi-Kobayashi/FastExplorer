$zip='ShellContextMenu/FilesContextMenuWrapper.cs'
$parallel=[IO.File]::ReadAllText("$f/$zip").Contains('CheckDestinations(i => versions[i].EnsureUnchanged());')
PatchCopy 'ShellContextMenu/FilesContextMenuWrapper.Extraction.cs' 'using var input = File.OpenRead(path);' 'Audit.Mark("openArchive"); using var input = File.OpenRead(path);'
foreach($pair in @(
    @('var extractionRoot = Path.TrimEndingDirectorySeparator','normalize'),
    @('var destinations = new Dictionary<string, bool>','entries'),
    @('foreach (var (_, destination) in entries)','parents'),
    @('foreach (var (_, destinationPath) in entries)','reparse'),
    @('var publications = entries.Where','capture'),
    @('var overwrites = publications.Keys','conflicts'),
    @('Directory.CreateDirectory(extractionRoot);','makeTemp'),
    @('var destinationByEntry = entries.ToDictionary','decode'),
    @('foreach (var publication in publications.Values) publication.EnsureUnchanged();','verify'),
    @('Directory.CreateDirectory(entry.IsDirectory ? destination','mkdir'),
    @('foreach (var (staging, destination) in prepared)','publish'),
    @('publications[destination].Publish(staging);','commit'),
    @('FileTransfer.DeleteTemporaryDirectory(stagingRoot);','cleanup')
)){
    if($parallel){
        if($pair[1] -eq 'conflicts'){$pair[0]='var overwrites = publications.Where'}
        if($pair[1] -eq 'verify'){$pair[0]='CheckDestinations(i => versions[i].EnsureUnchanged());'}
        if($pair[1] -eq 'commit'){$pair[0]='byPath[destination].Publish(staging);'}
    }
    PatchCopy $zip $pair[0] ('Audit.Mark("'+$pair[1]+'"); '+$pair[0])
}
$verify=if($parallel){'CheckDestinations(i => versions[i].EnsureUnchanged());'}else{'publication.EnsureUnchanged();'}
PatchCopy $zip $verify ($verify+' Audit.Mark("validated");')
PatchCopy $zip 'FileTransfer.EnsureNoReparseAncestors(destination);' 'Audit.Mark("checkPath"); FileTransfer.EnsureNoReparseAncestors(destination);'
