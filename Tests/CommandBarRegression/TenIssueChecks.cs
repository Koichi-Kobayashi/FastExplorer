using System.IO;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static CommandResult Run(CommandBarService service, string command, string? basePath = null)
    {
        var task = service.ExecuteCommandAsync(service.ParseInput(command, 0, basePath ?? root, true));
        Wait(() => task.IsCompleted);
        return task.GetAwaiter().GetResult();
    }
    private static void CheckTenIssues(string theme, bool collect)
    {
        var tests = new (string Name, Action Test)[]
        {
            ("01 file completion", CheckFileCompletion),
            ("02 unclosed quotation", CheckUnclosedQuotation),
            ("03 empty quoted argument", CheckEmptyArgument),
            ("04 invalid sort", CheckInvalidSort),
            ("05 invalid view", CheckInvalidView),
            ("06 nonexistent newtab", CheckNewTabValidation),
            ("07 environment file path", CheckEnvironmentFilePath),
            ("08 pane drive rooted path", CheckDriveRootedPath),
            ("09 home relative mutation", CheckHomeMutation)
        };
        foreach (var (name, test) in tests)
        {
            try { test(); Console.WriteLine("PASS ten-issue audit: " + theme + " " + name); }
            catch (Exception ex) when (collect)
            { string failure = theme + " " + name + ": " + ex.Message; auditFailures.Add(failure); Console.WriteLine("FAIL ten-issue audit: " + failure); }
        }
    }
    private static CommandBarService Service() => new(new FileSystemService((_, _) => { }));
    private static void CheckFileCompletion()
    {
        string directory = Path.Combine(root, "completion"); Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, "file with spaces.txt"), "data");
        var service = Service();
        var candidate = service.GetSuggestions("copy file", directory).FirstOrDefault(s => s.DisplayText == "file with spaces.txt");
        Assert(candidate != null, "copy cannot complete an existing file name");
        Assert(service.ParseInput(candidate!.CompletionText, 0, directory, false).Arguments.Single() == Path.Combine(directory, "file with spaces.txt"), "File completion must retain spaces in the name");
        Assert(!service.GetSuggestions("cd file", directory).Any(s => s.DisplayText == "file with spaces.txt"), "cd must not suggest files");
    }
    private static void CheckUnclosedQuotation()
    {
        string name = "unclosed-" + Guid.NewGuid() + ".txt";
        var result = Run(Service(), "touch \"" + name);
        Assert(!result.Success && !File.Exists(Path.Combine(root, name)), "An unclosed quote executed touch and created a file");
    }
    private static void CheckEmptyArgument()
    {
        var service = Service(); bool cleared = false;
        service.FilterRequested += (pattern, _) => cleared = pattern == "";
        Assert(Run(service, "filter \"\"").Success && cleared, "An explicitly empty quoted filter argument is lost, preventing filter reset");
    }
    private static void CheckInvalidSort()
    {
        var service = Service(); int requests = 0; service.SortChangeRequested += (_, _) => requests++;
        Assert(!Run(service, "sort banana").Success && requests == 0, "Invalid sort reports success and changes the sort order");
        Assert(Run(service, "sort SIZE").Success && requests == 1, "Valid case-insensitive sort must still execute");
    }
    private static void CheckInvalidView()
    {
        var service = Service(); int requests = 0; service.ViewModeChangeRequested += (_, _) => requests++;
        Assert(!Run(service, "view banana").Success && requests == 0, "Invalid view reports success and resets the view");
        Assert(Run(service, "view LIST").Success && requests == 1, "Valid view must still execute");
    }
    private static void CheckNewTabValidation()
    {
        var service = Service(); int requests = 0; service.NewTabRequested += (_, _) => requests++;
        Assert(!Run(service, "newtab missing-" + Guid.NewGuid()).Success && requests == 0, "newtab creates a tab for a nonexistent directory");
        Assert(Run(service, "newtab \"" + root + "\"").Success && requests == 1, "Existing directories must still open in a new tab");
    }
    private static void CheckEnvironmentFilePath()
    {
        string? old = Environment.GetEnvironmentVariable("FE_COMMAND_AUDIT_ROOT");
        Environment.SetEnvironmentVariable("FE_COMMAND_AUDIT_ROOT", root);
        string name = "environment-" + Guid.NewGuid() + ".txt";
        try { Assert(Run(Service(), "touch \"%FE_COMMAND_AUDIT_ROOT%\\" + name + "\"").Success && File.Exists(Path.Combine(root, name)), "touch does not expand an environment-variable path"); }
        finally { Environment.SetEnvironmentVariable("FE_COMMAND_AUDIT_ROOT", old); }
    }
    private static void CheckDriveRootedPath()
    {
        char unused = Enumerable.Range('D', 23).Select(i => (char)i).First(c => !DriveInfo.GetDrives().Any(d => char.ToUpperInvariant(d.Name[0]) == c));
        var service = Service(); string? navigation = null; service.NavigationRequested += (path, _) => { navigation = path; return Task.CompletedTask; };
        string osDirectory = Path.GetFileName(Environment.GetFolderPath(Environment.SpecialFolder.Windows));
        var result = Run(service, "cd \"\\" + osDirectory + "\"", unused + @":\Base");
        Assert(!result.Success && navigation == null, "A drive-root-relative cd uses the process drive instead of the target pane's drive");
    }
    private static void CheckExecutionSequence()
    {
        var service = Service(); string name = "command-ops-" + Guid.NewGuid();
        Assert(Run(service, "mkdir " + name).Success, "Execute mkdir");
        string directory = Path.Combine(root, name);
        Assert(Directory.Exists(directory), "mkdir must create the directory on disk");
        Assert(Run(service, "touch \"source file.txt\"", directory).Success, "Execute touch");
        File.WriteAllText(Path.Combine(directory, "source file.txt"), "command audit contents");
        Assert(Run(service, "copy \"source file.txt\" copy.txt", directory).Success && File.ReadAllText(Path.Combine(directory, "copy.txt")) == "command audit contents", "Execute copy and verify copied contents");
        Assert(Run(service, "ren copy.txt renamed.txt", directory).Success && File.Exists(Path.Combine(directory, "renamed.txt")) && !File.Exists(Path.Combine(directory, "copy.txt")), "Execute ren and verify paths");
        Assert(Run(service, "move renamed.txt moved.txt", directory).Success && File.Exists(Path.Combine(directory, "moved.txt")) && !File.Exists(Path.Combine(directory, "renamed.txt")), "Execute move and verify paths");
        Assert(Run(service, "del moved.txt", directory).Success && !File.Exists(Path.Combine(directory, "moved.txt")), "Execute del on only the isolated test file");
        string? navigation = null; service.NavigationRequested += (path, _) => { navigation = path; return Task.CompletedTask; };
        Assert(Run(service, "cd \"" + directory + "\"").Success && navigation == directory, "Execute cd");
        Assert(Run(service, "..", directory).Success && navigation == root, "Execute parent navigation");
        Assert(Run(service, "~", directory).Success && navigation == Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Execute home request");
        string? filter = null; service.FilterRequested += (pattern, _) => filter = pattern;
        Assert(Run(service, "find *.txt", directory).Success && filter == "*.txt", "Execute find");
        Assert(Run(service, "filter \"\"", directory).Success && filter == "", "Execute filter reset");
        string? sort = null; service.SortChangeRequested += (value, _) => sort = value;
        Assert(Run(service, "sort date", directory).Success && sort == "date", "Execute sort");
        string? view = null; service.ViewModeChangeRequested += (value, _) => view = value;
        Assert(Run(service, "view icons", directory).Success && view == "icons", "Execute view");
        int hidden = 0; service.ToggleHiddenRequested += _ => hidden++;
        Assert(Run(service, "hidden", directory).Success && hidden == 1, "Execute hidden");
        string? selection = null; service.SelectionRequested += (pattern, _) => selection = pattern;
        Assert(Run(service, "select *.txt", directory).Success && selection == "*.txt", "Execute select request (actual view also tested separately)");
        string? tab = null; service.NewTabRequested += (path, _) => tab = path;
        Assert(Run(service, "newtab .", directory).Success && tab == directory, "Execute newtab");
        int refreshed = 0; service.RefreshRequested += _ => refreshed++;
        Assert(Run(service, "refresh", directory).Success && refreshed == 1, "Execute refresh");
        Assert(Run(service, "help copy", directory).Success && Run(service, "help copy", directory).Message.Contains("copy <src> <dest>"), "Execute help");
        int settings = 0; service.SettingsRequested += () => settings++;
        Assert(Run(service, "settings", directory).Success && settings == 1, "Execute settings request without opening a real settings window");
        Console.WriteLine("PASS execution: mkdir touch copy ren move del cd .. ~ find filter sort view hidden select newtab refresh help settings");
    }

    private static void CheckHomeMutation()
    {
        string previous = Environment.CurrentDirectory; string name = "home-" + Guid.NewGuid() + ".txt";
        try { Environment.CurrentDirectory = root; Assert(!Run(Service(), "touch " + name, "").Success && !File.Exists(Path.Combine(root, name)), "A relative command from Home writes into the application's working directory"); }
        finally { Environment.CurrentDirectory = previous; }
    }
}
