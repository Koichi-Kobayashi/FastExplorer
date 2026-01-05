using System.Collections.ObjectModel;

namespace FastExplorer.Models
{
    /// <summary>
    /// デザイン時（XAMLデザイナー）用のExplorerTabサンプルデータクラス
    /// </summary>
    public class DesignTimeExplorerTab
    {
        /// <summary>
        /// デザイン時用のサンプルタブを取得します（静的プロパティ）
        /// </summary>
        public static ObservableCollection<ExplorerTab> SampleTabs { get; } = new ObservableCollection<ExplorerTab>
        {
            new ExplorerTab
            {
                Id = "design-time-tab-1",
                Title = "Sample Tab",
                CurrentPath = @"C:\Users\Sample",
                ViewModel = null! // ViewModelはデザイン時には不要
            }
        };
    }
}
