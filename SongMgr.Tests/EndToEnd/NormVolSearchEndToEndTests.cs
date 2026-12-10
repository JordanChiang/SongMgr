using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// 音量正規化's 搜尋 on a 歌庫 holding voiced katakana (ガ, ド, パ…): Jet 4.0's LIKE failed on those with
    /// 「記憶體不足」 for any keyword, so the search found nothing; it now finds the songs, by Enter or by 搜尋.
    /// </summary>
    [Trait("Category", "EndToEnd")]
    public class NormVolSearchEndToEndTests
    {
        const string Keyword = "NormVol_Singer_TextBox";
        const string Status = "NormVol_Status_Label";

        [DesktopFact]
        public void 搜尋_works_on_a_歌庫_with_voiced_katakana()
        {
            using (var app = new AppSession("normvolsearch"))
            {
                app.WriteSettings(6);
                app.InsertSong("100001", "國語", "Amy", "晴天");
                app.InsertSong("100002", "國語", "周杰倫", "稻香");
                app.InsertSong("300001", "日語", "ドラゴンズ", "ガンバレ");
                app.InsertSong("300002", "日語", "サクラ", "パレード");
                app.Start();
                app.ShowTab("音量正規化", Keyword);

                app.ChooseWithKeys("NormVol_SearchType_ComboBox", "歌手");
                app.EnterText(Keyword, "a");
                AppSession.WaitUntil(() => app.Value(Status).StartsWith("搜尋"), 30, "the 歌手 search to finish");
                Assert.Equal("搜尋完成，共 1 首歌曲。", app.Value(Status));
                app.Snap("歌手 a");

                app.ChooseWithKeys("NormVol_SearchType_ComboBox", "歌名");
                app.EnterText(Keyword, "レ");
                AppSession.WaitUntil(() => app.Value(Status) == "搜尋完成，共 2 首歌曲。", 30, "the 歌名 search to finish");
                app.Snap("歌名 レ");

                app.ChooseWithKeys("NormVol_SearchType_ComboBox", "其它語系");
                app.EnterText(Keyword, "ガン");   // 語系分類的關鍵字比對歌名
                app.Click("搜尋");
                AppSession.WaitUntil(() => app.Value(Status) == "搜尋完成，共 1 首歌曲。", 30, "the 其它語系 search to finish");
                app.Snap("其它語系");
            }
        }
    }
}
