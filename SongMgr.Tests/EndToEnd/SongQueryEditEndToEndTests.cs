using System.Data;
using System.Linq;
using CrazyKTV_SongMgr;
using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// 歌庫查詢的編輯模式 in the running program: 套用變更 of one song saves its new 歌手類別, and an edit that makes a
    /// song the 重複歌曲 of another (a 合唱 written in the other order) is ignored, the 歌庫 unchanged.
    /// </summary>
    [Trait("Category", "EndToEnd")]
    public class SongQueryEditEndToEndTests
    {
        static string SingerType(AppSession app, string id) =>
            Db.GetDataTable(app.Database, "select Song_SingerType from ktv_Song where Song_Id = '" + id + "'", "")
              .AsEnumerable().Single()[0].ToString();

        [DesktopFact]
        public void 套用變更_saves_one_songs_歌手類別_and_ignores_an_edit_that_makes_a_重複歌曲()
        {
            string mandarin = int.Parse(AppSession.Code6.Split(',')[AppSession.Langs.IndexOf("國語")]).ToString("D6");
            string taiwanese = int.Parse(AppSession.Code6.Split(',')[AppSession.Langs.IndexOf("台語")]).ToString("D6");

            using (var app = new AppSession("queryedit"))
            {
                // 加歌模式 4: the files stay where they are, so 套用變更 moves nothing.
                app.WriteSettings(6, ("SongMgrSongAddMode", "4"));
                app.InsertSong(mandarin, "國語", "周杰倫", "晴天");
                app.InsertSong("000001", "國語", "周杰倫&費玉清", "千里之外");
                app.InsertSong(taiwanese, "台語", "費玉清+周杰倫", "千里之外");
                Assert.Equal("0", SingerType(app, mandarin));

                app.Start();
                // Start-up fills the 歌庫查詢 lists again: choose only once it is done. 編輯模式 is enabled once the list shows songs.
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "資料初始化已完成。", 60, "資料初始化");
                app.ChooseWithKeys("SongQuery_QueryType_ComboBox", "全部歌曲");
                app.Click("查詢", onTab: "歌庫查詢");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label").StartsWith("總共查詢到 3 筆"), 30, "全部歌曲 to list 3 songs");
                app.Click("編輯模式");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已進入編輯模式...", 20, "編輯模式");

                // 晴天: 男歌星 → 女歌星.
                app.ClickRow("SongQuery_DataGridView", mandarin);
                AppSession.WaitUntil(() => app.Value("SongQuery_EditSongId_TextBox") == mandarin, 20, "晴天 in the edit panel");
                app.Choose("SongQuery_EditSongSingerType_ComboBox", "女歌星");
                app.Click("套用變更(A)");
                AppSession.WaitUntil(() => SingerType(app, mandarin) == "1", 30, "晴天 saved as 女歌星");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label").StartsWith("總共更新"), 30, "套用變更 to finish");
                Assert.StartsWith("總共更新 1 首歌曲,忽略重複歌曲 0 首,失敗 0 首", app.Value("SongQuery_QueryStatus_Label"));

                // 台語 千里之外 to 國語: the same 合唱 as 000001, the other way round, so a 重複歌曲.
                app.ClickRow("SongQuery_DataGridView", taiwanese);
                AppSession.WaitUntil(() => app.Value("SongQuery_EditSongId_TextBox") == taiwanese, 20, "台語 千里之外 in the edit panel");
                app.Choose("SongQuery_EditSongLang_ComboBox", "國語");
                AppSession.WaitUntil(() => app.Value("SongQuery_EditSongId_TextBox") != taiwanese, 20, "a 國語 number in 歌曲編號");
                string before = app.Value("SongQuery_QueryStatus_Label");
                app.Click("套用變更(A)");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") is string now && now != before && now.StartsWith("總共更新"), 30, "the second 套用變更 to finish");
                Assert.StartsWith("總共更新 0 首歌曲,忽略重複歌曲 1 首,失敗 0 首", app.Value("SongQuery_QueryStatus_Label"));

                Assert.Equal(new[] { (mandarin, "國語", "周杰倫", "晴天"), ("000001", "國語", "周杰倫&費玉清", "千里之外"), (taiwanese, "台語", "費玉清+周杰倫", "千里之外") },
                    app.Songs());
                Assert.Equal("1", SingerType(app, mandarin));
            }
        }
    }
}
