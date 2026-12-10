using System.Collections.Generic;
using System.Data;
using System.Data.Common;
using System.Linq;
using CrazyKTV_SongMgr;
using Xunit;
using static CrazyKTV_SongMgr.NormVolSearch;

namespace SongMgr.Tests.Search
{
    public sealed class NormVolLibrary : ScratchLibrary
    {
        public NormVolLibrary()
        {
            Build(Songs(), new (string, string)[0], new (string, string)[0]);
        }

        static IEnumerable<SongRecord> Songs()
        {
            yield return Song("000001", "國語", "周杰倫", "晴天");
            yield return Song("000002", "國語", "Love Band", "100% 純愛");
            yield return Song("000003", "國語", "a_b", "底線");
            yield return Song("000004", "國語", "Ｆ４", "流星雨");
            yield return Song("000005", "國語", "S.H.E", "Ｓｕｐｅｒ Ｓｔａｒ");
            yield return Song("000006", "國語", "[A]樂團", "[Live] 夜曲");
            yield return Song("100001", "台語", "江蕙", "家後");
            // 帶濁點的片假名: Jet 4.0 的 LIKE 一碰到就「記憶體不足」。
            yield return Song("300001", "日語", "ドラゴンズ", "ガンバレ");
            yield return Song("300002", "日語", "サクラ", "パレード");
        }

        static SongRecord Song(string id, string lang, string singer, string name) => new SongRecord
        {
            Id = id, Lang = lang, SingerType = "0", Singer = singer, SongName = name, Track = "1", SongType = "",
            Volume = "100", WordCount = name.Length.ToString(), PlayCount = "0", MB = "12.5", CreatDate = "2024/01/01 03:04:05",
            FileName = id + ".mpg", Path = @"D:\KTV\" + lang + @"\", Spell = "", SpellNum = "", SongStroke = "0", PenStyle = "", PlayState = "0",
        };
    }

    /// <summary>
    /// 音量正規化分頁的搜尋 (<see cref="NormVolSearch"/>)：Access 和 SQLite 歌庫找到同樣的歌，
    /// 歌庫有日文片假名時 Access 也不會「記憶體不足」。
    /// </summary>
    public class NormVolSearchTests : IClassFixture<NormVolLibrary>
    {
        readonly NormVolLibrary library;

        public NormVolSearchTests(NormVolLibrary library) { this.library = library; }

        public static IEnumerable<object[]> Both => new[] { new object[] { "Access" }, new object[] { "SQLite" } };

        List<string> Ids(string db, SearchType type, string keyword) =>
            NormVolSearch.Run(type, keyword, library.File(db)).AsEnumerable().Select(r => r["Song_Id"].ToString()).OrderBy(s => s).ToList();

        [Theory, MemberData(nameof(Both))]
        public void Singer_search_works_on_a_library_with_voiced_katakana(string db)
        {
            Assert.Equal(new[] { "000001" }, Ids(db, SearchType.Singer, "周"));
            Assert.Equal(new[] { "300001" }, Ids(db, SearchType.Singer, "ドラ"));
        }

        [Theory, MemberData(nameof(Both))]
        public void SongName_search_works_on_a_library_with_voiced_katakana(string db)
        {
            Assert.Equal(new[] { "100001" }, Ids(db, SearchType.SongName, "家"));
            Assert.Equal(new[] { "300002" }, Ids(db, SearchType.SongName, "パレ"));
        }

        [Theory, MemberData(nameof(Both))]
        public void Keyword_ignores_case_and_surrounding_spaces(string db)
        {
            Assert.Equal(new[] { "000002" }, Ids(db, SearchType.Singer, "  love band "));
        }

        [Theory, MemberData(nameof(Both))]
        public void Keyword_finds_both_half_and_full_width(string db)
        {
            Assert.Equal(new[] { "000004" }, Ids(db, SearchType.Singer, "F4"));
            Assert.Equal(new[] { "000005" }, Ids(db, SearchType.Singer, "Ｓ.Ｈ.Ｅ"));
            Assert.Equal(new[] { "000005" }, Ids(db, SearchType.SongName, "Super"));
            Assert.Equal(new[] { "000005" }, Ids(db, SearchType.Mandarin, "Star"));
        }

        [Theory, MemberData(nameof(Both))]
        public void Wildcard_characters_in_the_keyword_are_plain_text(string db)
        {
            Assert.Equal(new[] { "000002" }, Ids(db, SearchType.SongName, "100%"));
            Assert.Equal(new[] { "000003" }, Ids(db, SearchType.Singer, "_"));
            Assert.Empty(Ids(db, SearchType.Singer, "%"));
            // LIKE 的 [a] 是「含有 a」，會找到 a_b 和 Love Band；照字面找只有 [A]樂團。
            Assert.Equal(new[] { "000006" }, Ids(db, SearchType.Singer, "[a]"));
            Assert.Equal(new[] { "000006" }, Ids(db, SearchType.SongName, "["));
            Assert.Equal(new[] { "000006" }, Ids(db, SearchType.Mandarin, "[live]"));
        }

        [Theory, MemberData(nameof(Both))]
        public void Language_search_narrows_by_song_name_when_given_a_keyword(string db)
        {
            Assert.Equal(new[] { "000001", "000002", "000003", "000004", "000005", "000006" }, Ids(db, SearchType.Mandarin, ""));
            Assert.Equal(new[] { "000001" }, Ids(db, SearchType.Mandarin, "晴"));
            Assert.Equal(new[] { "100001" }, Ids(db, SearchType.Taiwanese, ""));
            Assert.Equal(new[] { "100001" }, Ids(db, SearchType.Taiwanese, "家後"));
            Assert.Equal(new[] { "300001", "300002" }, Ids(db, SearchType.OtherLang, ""));
            Assert.Equal(new[] { "300002" }, Ids(db, SearchType.OtherLang, "パレ"));
        }

        [Theory, MemberData(nameof(Both))]
        public void Language_search_does_not_match_the_singer(string db)
        {
            Assert.Empty(Ids(db, SearchType.Mandarin, "周杰倫"));
            Assert.Empty(Ids(db, SearchType.Taiwanese, "江蕙"));
            Assert.Empty(Ids(db, SearchType.OtherLang, "サクラ"));
        }

        [Theory, MemberData(nameof(Both))]
        public void All_songs_ignores_the_keyword(string db)
        {
            Assert.Equal(9, Ids(db, SearchType.All, "周").Count);
        }

        [Fact]
        public void Jet_like_fails_on_voiced_katakana_which_is_why_the_search_avoids_it()
        {
            using (DbConnection conn = Db.Open(library.Access))
            using (DbCommand cmd = Db.Command("SELECT COUNT(*) FROM ktv_Song WHERE Song_Singer LIKE '%a%'", conn))
            {
                Assert.ThrowsAny<DbException>(() => cmd.ExecuteScalar());
            }
        }
    }
}
