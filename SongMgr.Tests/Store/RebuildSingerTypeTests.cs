using System;
using System.Collections.Generic;
using CrazyKTV_SongMgr;
using SongMgr.Tests.Support;
using Xunit;

namespace SongMgr.Tests.Store
{
    /// <summary>
    /// 重建歌庫歌手 takes each singer's 歌手類別 from their songs. When those disagree (a singer first added from a
    /// 合唱 as 其他, later songs as 女歌星), a definite type wins over 其他 / 新進歌星 instead of whichever song
    /// Access happens to return first.
    /// </summary>
    public class RebuildSingerTypeTests : IDisposable
    {
        readonly string root = TestEnv.NewTempDir("rebuildtype");
        readonly Dictionary<string, object> saved = TestEnv.Capture();

        public RebuildSingerTypeTests()
        {
            TestEnv.UseScratchDatabases(root);
        }

        public void Dispose()
        {
            TestEnv.Restore(saved);
            TestEnv.DeleteDir(root);
        }

        static KeyValuePair<string, int> T(string type, int count) => new KeyValuePair<string, int>(type, count);

        [Fact]
        public void A_definite_type_wins_over_provisional_ones_even_when_outnumbered()
        {
            Assert.Equal("1", ProvisionalSingerType.ChooseForSinger(new[] { T("7", 5), T("1", 2) }));
            Assert.Equal("0", ProvisionalSingerType.ChooseForSinger(new[] { T("10", 3), T("0", 1) }));
            Assert.Equal("3", ProvisionalSingerType.ChooseForSinger(new[] { T("7", 4), T("3", 1) }));
        }

        [Fact]
        public void Among_non_provisional_types_the_most_common_wins_then_the_lowest()
        {
            Assert.Equal("3", ProvisionalSingerType.ChooseForSinger(new[] { T("1", 1), T("3", 4) }));
            Assert.Equal("2", ProvisionalSingerType.ChooseForSinger(new[] { T("0", 2), T("2", 3) }));
            Assert.Equal("0", ProvisionalSingerType.ChooseForSinger(new[] { T("2", 2), T("0", 2) }));
        }

        [Fact]
        public void Provisional_types_are_used_only_when_nothing_else_is_there()
        {
            Assert.Equal("7", ProvisionalSingerType.ChooseForSinger(new[] { T("7", 2) }));
            Assert.Equal("10", ProvisionalSingerType.ChooseForSinger(new[] { T("7", 1), T("10", 2) }));
        }

        [Fact]
        public void Types_the_rebuild_leaves_out_are_ignored()
        {
            // 8 歌星姓氏, 9 全部歌星 and anything past 10 never become a 歌庫歌手 type.
            Assert.Equal("1", ProvisionalSingerType.ChooseForSinger(new[] { T("9", 5), T("1", 1) }));
            Assert.Null(ProvisionalSingerType.ChooseForSinger(new[] { T("8", 1), T("11", 1) }));
        }

        [Fact]
        public void Reads_one_type_per_singer_from_the_歌庫()
        {
            foreach (var (id, type, singer, name) in new (string, string, string, string)[]
            {
                ("62555", "7", "潘姵莉", "花香香"), ("62556", "7", "潘姵莉", "聲聲愛"), ("50225", "1", "潘姵莉", "花離枝"),
                ("50088", "3", "陳祈信&潘姵莉", "露水情夢"), ("10001", "1", "蔡依林", "日不落"),
            })
            using (SongLibraryStore store = SongLibraryStore.OpenOrThrow())
            {
                store.InsertSong(new SongRecord
                {
                    Id = id, Lang = "台語", SingerType = type, Singer = singer, SongName = name, Track = "1", SongType = "",
                    Volume = "100", WordCount = name.Length.ToString(), PlayCount = "0", MB = "12.5", CreatDate = "2024/01/02 03:04:05",
                    FileName = singer + "_" + name + ".mpg", Path = @"D:\KTV\台語\", Spell = "ㄏㄒ", SpellNum = "42",
                    SongStroke = "12", PenStyle = "丨一", PlayState = "0",
                }, SongColumns.AllButReplayGain);
            }

            Dictionary<string, string> types = ProvisionalSingerType.SingerTypesFromSongs(Global.CrazyktvDatabaseFile);

            Assert.Equal("1", types["潘姵莉"]);
            Assert.Equal("3", types["陳祈信&潘姵莉"]);
            Assert.Equal("1", types["蔡依林"]);
        }
    }
}
