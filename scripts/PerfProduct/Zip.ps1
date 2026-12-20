$zip='ShellContextMenu/FilesContextMenuWrapper.cs'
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
    PatchCopy $zip $pair[0] ('Audit.Mark("'+$pair[1]+'"); '+$pair[0])
}
PatchCopy $zip 'publication.EnsureUnchanged();' 'publication.EnsureUnchanged(); Audit.Mark("validated");'
PatchCopy $zip 'FileTransfer.EnsureNoReparseAncestors(destination);' 'Audit.Mark("checkPath"); FileTransfer.EnsureNoReparseAncestors(destination);'
