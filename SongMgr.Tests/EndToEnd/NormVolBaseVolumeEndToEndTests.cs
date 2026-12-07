using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// 音量正規化's 基準音量 box: a value from 1 to 100 is saved to the 設定檔 when the user presses Enter (or leaves the
    /// box) and shows in 歌庫維護's 音量平衡 box too, which uses the same setting; anything else is refused.
    /// </summary>
    [Trait("Category", "EndToEnd")]
    public class NormVolBaseVolumeEndToEndTests
    {
        const string Box = "NormVol_BaseVol_TextBox";
        const string Setting = "SongMaintenanceReplayGainVolume";

        [DesktopFact]
        public void 基準音量_is_saved_and_shared_with_歌庫維護()
        {
            using (var app = new AppSession("normvolbase"))
            {
                app.WriteSettings(6, (Setting, "50"));
                app.Start();
                app.ShowTab("音量正規化", Box);
                Assert.Equal("50", app.Value(Box));

                app.EnterText(Box, "0");
                AppSession.WaitUntil(() => app.Value("NormVol_Status_Label").Contains("1 ~ 100"), 10, "the 1 ~ 100 message");
                app.Snap("基準音量 0 被拒絕");
                Assert.Equal("50", app.Setting(Setting));

                app.EnterText(Box, "070");
                AppSession.WaitUntil(() => app.Setting(Setting) == "70", 10, "基準音量 70 saved");
                Assert.Equal("70", app.Value(Box));
                app.Snap("基準音量 70 已儲存");

                app.GoToTab("歌庫維護");
                app.SelectSubTab("SongMaintenance_TabControl", "FFmpeg", "維護雜項", "我的最愛", "自訂語系", "FFmpeg", "資料庫結構");
                AppSession.WaitUntil(() => app.Value("SongMaintenance_ReplayGain_TextBox") == "70", 10, "歌庫維護 showing 70");
                app.Snap("歌庫維護 基準音量 70");
            }
        }

        [DesktopFact]
        public void 基準音量_outside_1_to_100_in_an_old_設定檔_becomes_50()
        {
            using (var app = new AppSession("normvolbad"))
            {
                app.WriteSettings(6, (Setting, "0"));
                app.Start();
                AppSession.WaitUntil(() => app.Setting(Setting) == "50", 30, "基準音量 0 replaced by 50");
                app.ShowTab("音量正規化", Box);
                Assert.Equal("50", app.Value(Box));
            }
        }

        [DesktopFact]
        public void 基準音量_is_locked_while_analysing_and_unlocked_after_停止分析()
        {
            using (var app = new AppSession("normvolstop"))
            {
                app.WriteSettings(6, (Setting, "50"));
                // Many songs on one short file, so the analysis is still running when 停止分析 is pressed.
                string file = app.MakeSongFile(@"國語\測試歌手_測試歌");
                for (int i = 1; i <= 300; i++)
                    app.InsertSong((100000 + i).ToString(), "國語", "測試歌手", "測試歌" + i, file);
                app.Start();
                app.ShowTab("音量正規化", Box);
                app.ChooseWithKeys("NormVol_SearchType_ComboBox", "全部歌曲");
                app.Click("搜尋");
                AppSession.WaitUntil(() => app.IsEnabled("NormVol_Start_Button"), 30, "the search to finish");

                app.Click("開始分析");
                AppSession.WaitUntil(() => !app.IsEnabled(Box), 10, "基準音量 locked");
                AppSession.WaitUntil(() => app.Value("NormVol_Status_Label").StartsWith("已分析"), 30, "the analysis to start");
                app.Snap("分析中 基準音量鎖定");

                app.Click("停止分析");
                AppSession.WaitUntil(() => app.IsEnabled(Box), 30, "基準音量 unlocked after 停止分析");
                AppSession.WaitUntil(() => app.Value("NormVol_Start_Button") == "開始分析" && app.IsEnabled("NormVol_Start_Button"), 10, "開始分析 back");
                Assert.Equal("已取消分析。", app.Value("NormVol_Status_Label"));
                Assert.Equal("50", app.Value(Box));
                app.Snap("停止分析後 基準音量解鎖");
            }
        }
    }
}
