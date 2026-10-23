using System.IO;
using System.Text.Json;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using Wpf.Ui.Controls;

internal static partial class Program
{
    private static void CheckSideTabInsertion(string root)
    {
        Assert(new WindowSettings().SideTabInsertionPosition == SideTabInsertionPosition.End, "New installations append side tabs");
        foreach (var value in new[] { null, "99", "-1", "2147483648", "1.5", "\"invalid\"", "null", "true", "{}", "[]" })
        {
            string property = value == null ? "" : ",\"SideTabInsertionPosition\":" + value;
            var decoded = JsonSerializer.Deserialize<WindowSettings>("{\"Width\":1234" + property + "}")!;
            Assert(decoded.SideTabInsertionPosition == SideTabInsertionPosition.End && decoded.Width == 1234,
                "Missing/invalid insertion preference preserves other settings: " + value);
        }

        foreach (string pane in new[] { "Single", "Left", "Right" })
        {
            var service = FakeService(Path.Combine(root, "side-insertion-" + pane + ".json"));
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service)
                { IsSplitPaneEnabled = pane != "Single" };
            var settingsVm = new SettingsViewModel(service);
            var tabs = pane == "Single" ? vm.Tabs : pane == "Left" ? vm.LeftPaneTabs : vm.RightPaneTabs;
            var groups = pane == "Right" ? vm.RightPaneTabGroups : vm.TabGroups;
            var otherTabs = pane == "Right" ? vm.LeftPaneTabs : vm.RightPaneTabs;
            var otherBefore = otherTabs.ToArray();
            void Select(ExplorerTab? tab)
            {
                if (pane == "Single") vm.SelectedTab = tab;
                else if (pane == "Left") vm.SelectedLeftPaneTab = tab;
                else vm.SelectedRightPaneTab = tab;
                // Deliberately activate the opposite pane; the clicked strip owns the add.
                vm.ActivePane = pane == "Right" ? 0 : 2;
            }
            ExplorerTab? Selected() => pane == "Single" ? vm.SelectedTab : pane == "Left" ? vm.SelectedLeftPaneTab : vm.SelectedRightPaneTab;
            foreach (bool grouped in new[] { false, true })
            foreach (bool expanded in new[] { false, true })
            foreach (int selectedIndex in new[] { -1, 0, 1, 2, 3 })
            foreach (int lockedCount in new[] { 0, 2 })
            foreach (var position in new[] { SideTabInsertionPosition.End, SideTabInsertionPosition.AfterSelected })
            {
                foreach (var old in tabs.ToArray()) { tabs.Remove(old); Invoke(old.ViewModel, "CleanupTabResources"); }
                groups.Clear();
                var group = new TabGroup { Id = "insertion-group", Header = "Insertion group", IsExpanded = expanded };
                if (grouped) groups.Add(group);
                var original = Enumerable.Range(0, 4).Select(i => Tab("Insert " + i, service)).ToArray();
                for (int i = 0; i < original.Length; i++)
                {
                    original[i].GroupId = grouped ? group.Id : null;
                    original[i].IsLocked = i < lockedCount;
                    tabs.Add(original[i]);
                }
                var source = selectedIndex < 0 ? null : original[selectedIndex];
                Select(source);
                settingsVm.SideTabInsertionPosition = position;
                Assert(tabs.SequenceEqual(original) && Selected() == source, pane + ": changing preference preserves existing order and selection");
                vm.CreateNewSideTab(source, pane == "Right");
                var added = Selected()!;
                bool after = position == SideTabInsertionPosition.AfterSelected && source != null;
                int expected = after ? source!.IsLocked ? lockedCount : selectedIndex + 1 : original.Length;
                Assert(tabs.Count == original.Length + 1 && tabs.IndexOf(added) == expected,
                    $"{pane}: {position}, group={grouped}, expanded={expanded}, source={selectedIndex}, locked={lockedCount}");
                Assert(!added.IsLocked && added.GroupId == (after && grouped ? group.Id : null), pane + ": new tab membership and unlocked state");
                Assert(tabs.Where(t => t != added).SequenceEqual(original), pane + ": existing tabs and lock order remain unchanged");
                Assert(group.IsExpanded == (after && grouped || expanded) && group.Header == "Insertion group", pane + ": only target group expands when needed");
                Assert(otherTabs.SequenceEqual(otherBefore), pane + ": add never uses the active opposite pane");
                Models.Add(added.ViewModel);
            }

            // Save the final group, lock order and newly selected tab through the real session API.
            var snapshot = tabs.ToArray();
            var selected = Selected();
            var settings = service.GetSettings();
            settings.IsSplitPaneEnabled = vm.IsSplitPaneEnabled;
            vm.SaveTabSession(settings); service.SaveSettings(settings);
            var decodedSession = JsonSerializer.Deserialize<WindowSettings>(File.ReadAllText((string)GetField(service, "_settingsFilePath")!),
                new JsonSerializerOptions { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
            Assert(decodedSession.SideTabInsertionPosition == SideTabInsertionPosition.AfterSelected, pane + ": insertion preference persists");
            var reloadedService = FakeService(Path.Combine(root, "side-insertion-reloaded-" + pane + ".json"));
            SetField(reloadedService, "_settings", decodedSession);
            var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: reloadedService)
                { IsSplitPaneEnabled = vm.IsSplitPaneEnabled };
            Invoke(restored, "RestoreTabs"); Pump();
            var restoredTabs = pane == "Single" ? restored.Tabs : pane == "Left" ? restored.LeftPaneTabs : restored.RightPaneTabs;
            var restoredSelected = pane == "Single" ? restored.SelectedTab : pane == "Left" ? restored.SelectedLeftPaneTab : restored.SelectedRightPaneTab;
            Assert(restoredTabs.Select(t => (t.CurrentPath, t.GroupId, t.IsLocked)).SequenceEqual(snapshot.Select(t => (t.CurrentPath, t.GroupId, t.IsLocked))), pane + ": session restores order, group IDs and locks");
            Assert(restoredTabs.IndexOf(restoredSelected!) == tabs.IndexOf(selected!), pane + ": session restores new selection");
            settingsVm.SideTabInsertionPosition = (SideTabInsertionPosition)99;
            Assert(settingsVm.SideTabInsertionPosition == SideTabInsertionPosition.End, "Invalid runtime setting defaults to End");
            foreach (var tab in restoredTabs) Models.Add(tab.ViewModel);
            Pump();
        }
    }
}
