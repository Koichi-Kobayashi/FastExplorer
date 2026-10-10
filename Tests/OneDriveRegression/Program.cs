using FastExplorer.Helpers;
using System.Security;

var checks = 0;
void Check(bool condition, string message)
{
    checks++;
    if (!condition) throw new InvalidOperationException(message);
}

const string personal = @"C:\Users\Test\OneDrive";
const string business = @"D:\Sync\OneDrive - Contoso";
const string secondBusiness = @"E:\OneDrive - CompanyB";
IReadOnlyList<(string Name, string Path)> Detect(
    string? generic = null, string? consumer = null, string? commercial = null,
    string?[]? accounts = null, string? userCommercial = null) =>
    OneDriveFolders.GetFolders(
        (name, target) => target == EnvironmentVariableTarget.User
            ? name == "OneDriveCommercial" ? userCommercial : null
            : name switch { "OneDrive" => generic, "OneDriveConsumer" => consumer, "OneDriveCommercial" => commercial, _ => null },
        () => accounts ?? Array.Empty<string?>(),
        path => new[] { personal, business, secondBusiness, @"D:\CustomSync", @"C:\" }.Contains(path, StringComparer.OrdinalIgnoreCase));

var folders = Detect(generic: personal);
Check(folders.Count == 1 && folders[0] == ("OneDrive", personal), "Personal folder.");
folders = Detect(generic: @"c:\users\test\onedrive\", consumer: personal,
    accounts: new[] { personal + "/", personal + @"\..\OneDrive\" });
Check(folders.Count == 1 && folders[0].Path == personal, "Case, separators, dot segments and registry duplicates.");
folders = Detect(commercial: business);
Check(folders.Count == 1 && folders[0] == ("OneDrive - Contoso", business), "Business folder outside user profile.");
folders = Detect(generic: business, consumer: personal, commercial: business);
Check(folders.Count == 2 && folders.Any(f => f.Path == personal) && folders.Any(f => f.Path == business), "Personal plus Business.");
Check(Detect(generic: @"C:\Missing\OneDrive").Count == 0, "Unavailable folder omitted.");
Check(Detect().Count == 0, "No settings yields no entries.");
Check(Detect(generic: "", consumer: "   ", commercial: "relative\\OneDrive",
    accounts: new[] { "C:\\bad\0path", "C:OneDrive" }).Count == 0, "Invalid, empty and relative paths omitted.");
folders = Detect(accounts: new[] { personal, business, secondBusiness });
Check(folders.Count == 3, "Multiple registry accounts without environment variables.");
folders = Detect(commercial: business, accounts: new[] { business, secondBusiness });
Check(folders.Count == 2, "Additional business account and duplicate removal.");
folders = Detect(userCommercial: business);
Check(folders.Count == 1 && folders[0].Path == business, "User variable available when process variable is absent.");
folders = Detect(accounts: new[] { @"D:\CustomSync" });
Check(folders.Single().Name == "CustomSync", "Custom root retains folder display name.");
Check(Detect(generic: @"C:\").Single().Path == @"C:\", "Drive root keeps its separator.");
folders = OneDriveFolders.GetFolders((_, _) => throw new SecurityException(),
    () => new[] { business }, _ => true);
Check(folders.Single().Path == business, "Registry detection survives blocked environment reads.");
folders = OneDriveFolders.GetFolders((_, _) => personal,
    () => throw new UnauthorizedAccessException(), _ => true);
Check(folders.Single().Path == personal, "Environment detection survives blocked registry reads.");
folders = OneDriveFolders.GetFolders((name, _) => name == "OneDriveConsumer" ? personal : business,
    () => Array.Empty<string?>(), path => path == personal ? throw new IOException() : true);
Check(folders.Single().Path == business, "One inaccessible candidate does not hide other accounts.");
foreach (var key in new[] { "Personal", "personal", "Business1", "Business12", "business2" })
    Check(OneDriveFolders.IsAccountKey(key), "Known account key: " + key);
foreach (var key in new[] { "Business", "BusinessX", "Business1\\Other", "Other", "Business-1" })
    Check(!OneDriveFolders.IsAccountKey(key), "Unrelated key ignored: " + key);

Console.WriteLine($"PASS: {checks} OneDrive regression checks.");
