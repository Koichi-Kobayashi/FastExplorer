using System.Collections.Specialized;
using System.IO;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using Wpf.Ui.Controls;

internal static partial class Program
{
    private static void CheckPaneSelectionAfterMove(string root)
    {
        var cases = new (string Name, string?[] Groups, int Selected, int[] Moving, int Expected, bool Group)[] {
            ("中央のタブを移動したら右隣を選択", [null, null, null, null, null], 2, [2], 3, false),
            ("末尾のタブを移動したら左隣を選択", [null, null, null, null, null], 4, [4], 3, false),
            ("先頭のタブを移動したら次を選択", [null, null, null, null, null], 0, [0], 1, false),
            ("未選択タブの移動では選択を維持", [null, null, null, null, null], 3, [1], 3, false),
            ("右側の同じグループを優先", [null, "g", null, "g", "g"], 1, [1], 3, false),
            ("右側になければ左側の同じグループを優先", [null, "g", null, "g", null], 3, [3], 1, false),
            ("グループに残るタブがなければ右隣を選択", [null, null, "g", null, null], 2, [2], 3, false),
            ("グループ移動では移動元の右隣を選択", [null, "g", "g", "g", null], 2, [1, 2, 3], 4, true),
            ("末尾のグループ移動では左隣を選択", [null, null, "g", "g", "g"], 3, [2, 3, 4], 1, true),
            ("未選択グループの移動では選択を維持", [null, "g", "g", null, null], 4, [1, 2], 4, true)
        };
        foreach (bool right in new[] { true, false })
        foreach (var scenario in cases)
        {
            var service = FakeService(Path.Combine(root, "pane-selection-" + Guid.NewGuid() + ".json"));
            var model = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
            var source = right ? model.LeftPaneTabs : model.RightPaneTabs;
            var destination = right ? model.RightPaneTabs : model.LeftPaneTabs;
            var group = new TabGroup { Id = "g", Header = "選択テスト" };
            (right ? model.TabGroups : model.RightPaneTabGroups).Add(group);
            var tabs = scenario.Groups.Select((groupId, index) => {
                var tab = Tab("選択テスト" + index, service); tab.GroupId = groupId; return tab;
            }).ToArray();
            foreach (var tab in tabs) source.Add(tab);
            destination.Add(Tab("移動先", service));
            if (right) { model.SelectedLeftPaneTab = tabs[scenario.Selected]; model.SelectedRightPaneTab = destination[0]; }
            else { model.SelectedRightPaneTab = tabs[scenario.Selected]; model.SelectedLeftPaneTab = destination[0]; }
            // WPFのコレクション変更によって途中で選択が変わっても、移動前の選択を基準にする。
            source.CollectionChanged += (_, args) => {
                if (args.Action != NotifyCollectionChangedAction.Remove) return;
                if (right) model.SelectedLeftPaneTab = source.FirstOrDefault();
                else model.SelectedRightPaneTab = source.FirstOrDefault();
            };
            bool success = scenario.Group ? model.MoveTabGroupToPane(group, right)
                : model.MoveTabToPane(tabs[scenario.Moving[0]], right);
            Assert(success, scenario.Name + ": ペイン移動が成功する");
            Assert((right ? model.SelectedLeftPaneTab : model.SelectedRightPaneTab) == tabs[scenario.Expected], scenario.Name);
            Assert(source.SequenceEqual(tabs.Where((_, index) => !scenario.Moving.Contains(index))), "元ペインの残りの順序を保持する");
            Assert(model.ActivePane == (right ? 2 : 0), "移動先ペインをアクティブにする");
            Assert(model.ClosedTabs.Count == 0, "ペイン移動を閉じたタブの履歴に追加しない");
            if (!scenario.Group)
            {
                // 同じ配置から通常の「閉じる」を実行して選択先が一致することも確認する。
                var closeModel = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
                var copies = scenario.Groups.Select((groupId, index) => {
                    var tab = Tab("閉じる比較" + index, service); tab.GroupId = groupId; return tab;
                }).ToArray();
                foreach (var tab in copies) closeModel.Tabs.Add(tab);
                closeModel.SelectedTab = copies[scenario.Selected];
                closeModel.CloseTabCommand.Execute(copies[scenario.Moving[0]]);
                Assert(closeModel.SelectedTab == copies[scenario.Expected], scenario.Name + ": 閉じる場合と選択先が一致する");
            }
        }
    }
}
