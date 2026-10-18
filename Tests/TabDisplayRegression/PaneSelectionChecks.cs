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
            service.GetSettings().BackgroundTabRefreshThreshold = 6;
            var model = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
            var source = right ? model.LeftPaneTabs : model.RightPaneTabs;
            var destination = right ? model.RightPaneTabs : model.LeftPaneTabs;
            var group = new TabGroup { Id = "g", Header = "選択テスト" };
            (right ? model.TabGroups : model.RightPaneTabGroups).Add(group);
            var tabs = scenario.Groups.Select((groupId, index) => {
                var tab = Tab("選択テスト" + index, service); tab.GroupId = groupId;
                tab.ViewModel.CurrentPath = tab.CurrentPath; return tab;
            }).ToArray();
            foreach (var tab in tabs) source.Add(tab);
            destination.Add(Tab("移動先", service));
            if (right) { model.SelectedLeftPaneTab = tabs[scenario.Selected]; model.SelectedRightPaneTab = destination[0]; }
            else { model.SelectedRightPaneTab = tabs[scenario.Selected]; model.SelectedLeftPaneTab = destination[0]; }
            var activity = source.Concat(destination).Select(tab => {
                // 実クラウドへの照会を行わず、実際のキャンセル世代と通知回数を観測する。
                var session = new CloudStatusSession(() => Task.FromResult<IReadOnlyList<(string Name, string Path)>>([]));
                session.SetPath(tab.ViewModel.CurrentPath);
                session.SetActive((bool)GetField(tab.ViewModel, "<IsTabVisible>k__BackingField")!);
                SetField(tab.ViewModel, "_cloudStatus", session);
                return (Tab: tab, Session: session, Active: session.IsActive, Generation: session.Generation);
            }).ToArray();
            bool policyStayedStable = true;
            // WPFのコレクション変更によって途中で選択が変わっても、移動前の選択を基準にする。
            source.CollectionChanged += (_, args) => {
                if (args.Action != NotifyCollectionChangedAction.Remove) return;
                if (right) model.SelectedLeftPaneTab = source.FirstOrDefault();
                else model.SelectedRightPaneTab = source.FirstOrDefault();
                policyStayedStable &= activity.All(state => !(bool)GetField(state.Tab.ViewModel, "_keepHiddenTabUpdated")!);
            };
            bool success = scenario.Group ? model.MoveTabGroupToPane(group, right)
                : model.MoveTabToPane(tabs[scenario.Moving[0]], right);
            Assert(success, scenario.Name + ": ペイン移動が成功する");
            Assert((right ? model.SelectedLeftPaneTab : model.SelectedRightPaneTab) == tabs[scenario.Expected], scenario.Name);
            Assert(source.SequenceEqual(tabs.Where((_, index) => !scenario.Moving.Contains(index))), "元ペインの残りの順序を保持する");
            Assert(model.ActivePane == (right ? 2 : 0), "移動先ペインをアクティブにする");
            Assert(model.ClosedTabs.Count == 0, "ペイン移動を閉じたタブの履歴に追加しない");
            Assert(policyStayedStable, "途中のタブ数減少でバックグラウンド更新ポリシーを切り替えない");
            foreach (var state in activity)
            {
                bool visible = state.Tab == model.SelectedLeftPaneTab || state.Tab == model.SelectedRightPaneTab;
                Assert(state.Session.IsActive == visible, "移動後の左右の表示タブだけをアクティブにする");
                long renewals = state.Session.Generation - state.Generation;
                Assert(renewals == (state.Active == visible ? 0 : 1),
                    scenario.Name + $": 途中状態でクラウド取得を停止・再開しない（更新回数={renewals}）");
            }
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
        foreach (bool right in new[] { true, false })
        {
            var service = FakeService(Path.Combine(root, "suspended-pane-move-" + Guid.NewGuid() + ".json"));
            var model = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
            var moving = Tab("非表示中に移動", service);
            model.LeftPaneTabs.Add(right ? moving : Tab("左", service));
            model.RightPaneTabs.Add(right ? Tab("右", service) : moving);
            model.SelectedLeftPaneTab = model.LeftPaneTabs[0]; model.SelectedRightPaneTab = model.RightPaneTabs[0];
            Invoke(model, "SetWindowSuspended", true);
            Assert(model.MoveTabToPane(moving, right), "非表示ウィンドウでも最後のタブの移動を完了する");
            var home = (right ? model.SelectedLeftPaneTab : model.SelectedRightPaneTab)!;
            Models.Add(home.ViewModel);
            Assert(home.ViewModel.IsHomePage && !(bool)GetField(home.ViewModel, "<IsTabVisible>k__BackingField")!,
                "移動中に作成したホームもウィンドウ再表示まで更新を休止する");
            Invoke(model, "SetWindowSuspended", false);
            Assert((bool)GetField(home.ViewModel, "<IsTabVisible>k__BackingField")! &&
                (bool)GetField(moving.ViewModel, "<IsTabVisible>k__BackingField")!, "再表示時には左右の表示タブを再開する");
        }
    }
}
