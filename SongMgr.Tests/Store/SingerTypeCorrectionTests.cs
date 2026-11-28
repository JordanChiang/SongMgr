using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using CrazyKTV_SongMgr;
using SongMgr.Tests.Support;
using Xunit;

namespace SongMgr.Tests.Store
{
    /// <summary>
    /// 加歌 and 重建歌庫歌手 correct a 歌庫歌手 whose 歌手類別 is still provisional (其他 / 新進歌星) once one of their own
    /// songs states the real type: <see cref="SongLibraryStore.UpdateSingerType"/> rewrites only that singer's
    /// Singer_Type, <see cref="SongLibraryStore.UpdateProvisionalSongSingerType"/> their solo songs still provisional.
    /// </summary>
    public class SingerTypeCorrectionTests : IDisposable
    {
        readonly string root = TestEnv.NewTempDir("singertype");
        readonly Dictionary<string, object> saved = TestEnv.Capture();

        public SingerTypeCorrectionTests()
        {
            TestEnv.UseScratchDatabases(root);
            using (var conn = Db.OpenConn(Global.CrazyktvDatabaseFile))
            using (var cmd = Db.Command("delete * from ktv_Singer", conn))
            {
                cmd.ExecuteNonQuery();
            }
            using (SongLibraryStore store = SongLibraryStore.Open(SingerTable.Library))
            {
                store.InsertSinger(SingerTable.Library, "1", "潘姵莉", "7", NameSpell.Of("潘姵莉"));
                store.InsertSinger(SingerTable.Library, "2", "蔡依林", "1", NameSpell.Of("蔡依林"));
            }
        }

        public void Dispose()
        {
            TestEnv.Restore(saved);
            TestEnv.DeleteDir(root);
        }

        static Dictionary<string, string> Singers() =>
            Db.GetDataTable(Global.CrazyktvDatabaseFile, "select Singer_Name, Singer_Type from ktv_Singer", "").AsEnumerable()
                .ToDictionary(r => r["Singer_Name"].ToString(), r => r["Singer_Type"].ToString());

        [Fact]
        public void Rewrites_only_the_named_singers_type()
        {
            int changed;
            using (SongLibraryStore store = SongLibraryStore.Open(SingerTable.Library))
            {
                changed = store.UpdateSingerType(SingerTable.Library, "潘姵莉", "1");
            }

            Assert.Equal(1, changed);
            Assert.Equal(new Dictionary<string, string> { ["潘姵莉"] = "1", ["蔡依林"] = "1" }, Singers());
        }

        static void InsertSong(string id, string singerType, string singer, string name)
        {
            using (SongLibraryStore store = SongLibraryStore.OpenOrThrow())
            {
                store.InsertSong(new SongRecord
                {
                    Id = id, Lang = "台語", SingerType = singerType, Singer = singer, SongName = name, Track = "1", SongType = "",
                    Volume = "100", WordCount = name.Length.ToString(), PlayCount = "0", MB = "12.5", CreatDate = "2024/01/02 03:04:05",
                    FileName = singer + "_" + name + ".mpg", Path = @"D:\KTV\台語\", Spell = "ㄏㄒ", SpellNum = "42",
                    SongStroke = "12", PenStyle = "丨一", PlayState = "0",
                }, SongColumns.AllButReplayGain);
            }
        }

        static Dictionary<string, string> SongTypes() =>
            Db.GetDataTable(Global.CrazyktvDatabaseFile, "select Song_Id, Song_SingerType from ktv_Song", "").AsEnumerable()
                .ToDictionary(r => r["Song_Id"].ToString(), r => r["Song_SingerType"].ToString());

        [Fact]
        public void Songs_take_the_corrected_type_only_where_theirs_is_still_provisional()
        {
            InsertSong("300001", "7", "潘姵莉", "花香香");
            InsertSong("300002", "10", "潘姵莉", "聲聲愛");
            InsertSong("300003", "5", "潘姵莉", "某首歌");          // definite: kept
            InsertSong("300004", "3", "陳祈信&潘姵莉", "露水情夢");  // 合唱: kept
            InsertSong("300005", "7", "沒聽過", "別人的歌");         // another singer: kept

            List<(string Id, string SongName, string OldType)> changed;
            using (SongLibraryStore store = SongLibraryStore.OpenOrThrow())
            {
                changed = store.UpdateProvisionalSongSingerType("潘姵莉", "1");
            }

            // What the 操作記錄 lists: each song changed and the type it had.
            Assert.Equal(new[] { ("300001", "花香香", "7"), ("300002", "聲聲愛", "10") }, changed);
            Assert.Equal(new Dictionary<string, string>
            {
                ["300001"] = "1", ["300002"] = "1", ["300003"] = "5", ["300004"] = "3", ["300005"] = "7",
            }, SongTypes());
        }

        [Fact]
        public void The_操作記錄_names_the_singer_the_change_and_every_song()
        {
            Assert.Equal(new[]
            {
                "【加歌頁面】歌手「潘姵莉」的歌手類別由「其他」更正為「女歌星」, 一併更正 2 首歌曲的歌手類別:",
                "【加歌頁面】　62555 潘姵莉 - 花香香(瑞影): 其他 → 女歌星",
                "【加歌頁面】　62556 潘姵莉 - 聲聲愛(瑞影): 新進歌星 → 女歌星",
            }, ProvisionalSingerType.CorrectionLog("【加歌頁面】", "潘姵莉", "7", "1",
                new[] { ("62555", "花香香(瑞影)", "7"), ("62556", "聲聲愛(瑞影)", "10") }));

            // 重建歌庫歌手 without an earlier ktv_Singer entry, and a singer with no songs to correct.
            Assert.Equal(new[] { "【歌手管理】重建歌庫歌手: 歌手「劉家榮」的歌手類別為「男歌星」, 一併更正 1 首歌曲的歌手類別:", "【歌手管理】重建歌庫歌手: 　60251 劉家榮 - 彼一暝: 其他 → 男歌星" },
                ProvisionalSingerType.CorrectionLog("【歌手管理】重建歌庫歌手: ", "劉家榮", null, "0", new[] { ("60251", "彼一暝", "7") }));
            Assert.Equal(new[] { "【加歌頁面】歌手「新人甲」的歌手類別由「新進歌星」更正為「男歌星」" },
                ProvisionalSingerType.CorrectionLog("【加歌頁面】", "新人甲", "10", "0", new (string, string, string)[0]));
        }

        [Fact]
        public void An_unknown_singer_changes_nothing()
        {
            using (SongLibraryStore store = SongLibraryStore.Open(SingerTable.Library))
            {
                Assert.Equal(0, store.UpdateSingerType(SingerTable.Library, "沒這個人", "1"));
                Assert.Empty(store.UpdateProvisionalSongSingerType("沒這個人", "1"));
            }

            Assert.Equal(new Dictionary<string, string> { ["潘姵莉"] = "7", ["蔡依林"] = "1" }, Singers());
        }
    }
}
