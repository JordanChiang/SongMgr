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
    }
}
