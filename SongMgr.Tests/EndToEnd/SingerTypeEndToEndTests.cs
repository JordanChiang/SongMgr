using System.Collections.Generic;
using System.Data;
using System.Linq;
using CrazyKTV_SongMgr;
using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// 歌庫監視加歌 in the running program corrects a 歌庫歌手 still listed with a 暫定歌手類別 (其他 / 新進歌星, as a
    /// singer first added from a 合唱 gets) once a solo song's folder states the real type, together with that
    /// singer's older solo songs still provisional, and leaves definite types and 合唱 alone. 重建歌庫歌手 does the
    /// same from the types the singer's songs already have. Checked in the sandbox's ktv_Song and ktv_Singer.
    /// </summary>
    [Trait("Category", "EndToEnd")]
    public class SingerTypeEndToEndTests
    {
        static void InsertSinger(AppSession app, string id, string name, string type) =>
            app.Execute("insert into ktv_Singer (Singer_Id, Singer_Name, Singer_Type, Singer_Spell, Singer_Strokes, Singer_SpellNum, Singer_PenStyle) values (@a,@b,@c,@d,@e,@f,@g)",
                id, name, type, "ㄆㄆㄌ", "15", "111", "丶丨");

        static Dictionary<string, string> SongTypes(AppSession app) =>
            Db.GetDataTable(app.Database, "select Song_SongName, Song_SingerType from ktv_Song", "").AsEnumerable()
                .ToDictionary(r => r["Song_SongName"].ToString(), r => r["Song_SingerType"].ToString());

        static Dictionary<string, string> SingerTypes(AppSession app) =>
            Db.GetDataTable(app.Database, "select Singer_Name, Singer_Type from ktv_Singer", "").AsEnumerable()
                .ToDictionary(r => r["Singer_Name"].ToString(), r => r["Singer_Type"].ToString());

        [DesktopFact]
        public void 歌庫監視加歌_corrects_a_provisional_歌手類別_from_the_folder()
        {
            using (var app = new AppSession("singertype"))
            {
                app.WatchMonitorFolder(6);
                InsertSinger(app, "1", "潘姵莉", "7");   // 其他: first seen in a 合唱
                InsertSinger(app, "2", "新人甲", "10");  // 新進歌星: what 重建歌庫歌手 gives
                InsertSinger(app, "3", "蔡依林", "1");   // 女歌星: definite, stays
                // Songs already in the 歌庫 under the provisional types.
                app.InsertSong("300001", "台語", "潘姵莉", "花香香", app.MakeSongFile(@"台語\女\潘姵莉\潘姵莉_花香香"));
                app.InsertSong("300002", "台語", "陳祈信&潘姵莉", "露水情夢", app.MakeSongFile(@"台語\合唱\陳祈信&潘姵莉\陳祈信&潘姵莉_露水情夢"));
                app.InsertSong("000001", "國語", "新人甲", "第零首", app.MakeSongFile(@"國語\男\新人甲\新人甲_第零首"));
                app.Execute("update ktv_Song set Song_SingerType = 7 where Song_Id = '300001'");
                app.Execute("update ktv_Song set Song_SingerType = 3 where Song_Id = '300002'");
                app.Execute("update ktv_Song set Song_SingerType = 10 where Song_Id = '000001'");

                app.MakeSongFile(@"台語\女\潘姵莉\潘姵莉_花離枝");
                app.MakeSongFile(@"國語\男\新人甲\新人甲_第一首");
                app.MakeSongFile(@"國語\男\蔡依林\蔡依林_日不落");
                app.MakeSongFile(@"台語\合唱\陳雷&潘姵莉\陳雷&潘姵莉_愛人醉落去");

                app.Start();
                AppSession.WaitUntil(() => app.Songs().Count == 7, 120, "歌庫監視 to add 4 songs");
                AppSession.WaitUntil(() => SongTypes(app)["第零首"] != "10", 30, "the older songs corrected");
                app.Snap("added");
                Assert.Empty(app.Dialogs());

                Assert.Equal(new Dictionary<string, string>
                {
                    ["花離枝"] = "1",       // 女 folder over 其他
                    ["第一首"] = "0",       // 男 folder over 新進歌星
                    ["日不落"] = "1",       // 蔡依林 is 女歌星 whatever the folder says
                    ["愛人醉落去"] = "3",   // 合唱
                    ["花香香"] = "1",       // 潘姵莉's older 其他 song follows her corrected type
                    ["第零首"] = "0",       // 新人甲's older 新進歌星 song too
                    ["露水情夢"] = "3",     // a 合唱 she is in is not hers alone
                }, SongTypes(app));

                Dictionary<string, string> singers = SingerTypes(app);
                Assert.Equal("1", singers["潘姵莉"]);
                Assert.Equal("0", singers["新人甲"]);
                Assert.Equal("1", singers["蔡依林"]);
            }
        }

        [DesktopFact]
        public void 重建歌庫歌手_takes_the_definite_type_when_a_singers_songs_disagree()
        {
            using (var app = new AppSession("rebuildsinger"))
            {
                app.WriteSettings(6);
                // The 其他 songs go in first, so Access's First() over 潘姵莉's songs is 其他.
                app.InsertSong("300001", "台語", "潘姵莉", "花香香");
                app.InsertSong("300002", "台語", "潘姵莉", "聲聲愛");
                app.InsertSong("300003", "台語", "潘姵莉", "花離枝");
                app.InsertSong("300004", "台語", "新人甲", "第一首");
                app.InsertSong("300005", "台語", "新人甲", "第二首");
                app.Execute("update ktv_Song set Song_SingerType = 7 where Song_Id in ('300001', '300002')");
                app.Execute("update ktv_Song set Song_SingerType = 1 where Song_Id = '300003'");
                app.Execute("update ktv_Song set Song_SingerType = 10 where Song_Singer = '新人甲'");
                InsertSinger(app, "1", "潘姵莉", "7");

                app.Start();
                app.Click("重建歌庫歌手", onTab: "歌手管理");
                app.Answer("確認提示", "是(Y)");
                AppSession.WaitUntil(() => app.Value("SingerMgr_Tooltip_Label").StartsWith("總共重建"), 60, "重建歌庫歌手 to finish");

                Dictionary<string, string> singers = SingerTypes(app);
                Assert.Equal("1", singers["潘姵莉"]);   // 女歌星 over 其他, though 其他 is first and more common
                Assert.Equal("10", singers["新人甲"]);  // only 新進歌星 songs: stays provisional
                Assert.Equal(2, singers.Count);
                // 潘姵莉's 其他 songs follow her definite type; 新人甲 has none to follow.
                Dictionary<string, string> songs = SongTypes(app);
                Assert.Equal(new[] { "1", "1", "1", "10", "10" }, new[] { "花香香", "聲聲愛", "花離枝", "第一首", "第二首" }.Select(n => songs[n]));
            }
        }
    }
}
