using System.Data;
using System.Data.Common;

namespace CrazyKTV_SongMgr
{
    /// <summary>
    /// 音量正規化分頁的搜尋：依 <see cref="SearchType"/> 和關鍵字從 ktv_Song 取出要分析的歌曲。
    /// </summary>
    public static class NormVolSearch
    {
        /// <summary>搜尋方式，順序和分頁上的下拉選單一樣。</summary>
        public enum SearchType { Singer = 0, SongName = 1, Mandarin = 2, Taiwanese = 3, OtherLang = 4, All = 5 }

        /// <summary>歌手和歌名搜尋一定要有關鍵字，其他方式的關鍵字可有可無 (有的話比對歌手)。</summary>
        public static bool NeedsKeyword(SearchType type) => type == SearchType.Singer || type == SearchType.SongName;

        /// <summary>
        /// 歌手或歌名含有關鍵字 (不分大小寫) 的條件。不用 LIKE：Jet 4.0 的 LIKE 和文字比對的 InStr 遇到
        /// 帶濁點的片假名 (ガ、ド、パ…) 會回報「記憶體不足」，有日文歌的歌庫一搜就失敗；
        /// 二進位比對的 InStr 沒有這個問題，關鍵字裡的 % _ [ 也照字面找。
        /// </summary>
        public static string Contains(string column) => "InStr(1,LCase(" + column + "),LCase(@Keyword),0) <>0";

        public static string Sql(SearchType type, string keyword)
        {
            bool hasKeyword = !string.IsNullOrEmpty(keyword);
            string where;
            switch (type)
            {
                case SearchType.Singer:    where = "WHERE " + Contains("Song_Singer") + " "; break;
                case SearchType.SongName:  where = "WHERE " + Contains("Song_SongName") + " "; break;
                case SearchType.Mandarin:  where = "WHERE Song_Lang = '國語' "; break;
                case SearchType.Taiwanese: where = "WHERE Song_Lang = '台語' "; break;
                case SearchType.OtherLang: where = "WHERE Song_Lang NOT IN ('國語', '台語') "; break;
                default:                   where = ""; break;
            }
            if (hasKeyword && !NeedsKeyword(type) && type != SearchType.All)
                where += "AND " + Contains("Song_Singer") + " ";

            return
                "SELECT Song_Id, Song_Lang, Song_SongName, Song_Singer, " +
                "       Song_Volume, Song_Track, Song_Path, Song_FileName, Song_ReplayGain " +
                "FROM ktv_Song " +
                where +
                "ORDER BY Song_Lang, Song_Singer, Song_SongName";
        }

        /// <summary>搜尋 <paramref name="databaseFile"/> (Access 或 SQLite)，關鍵字前後的空白不算。</summary>
        public static DataTable Run(SearchType type, string keyword, string databaseFile)
        {
            keyword = (keyword ?? "").Trim();
            string sql = Sql(type, keyword);
            using (DbConnection conn = Db.Open(databaseFile))
            using (DbCommand cmd = Db.Command(sql, conn))
            {
                if (sql.Contains("@Keyword")) cmd.Parameters.AddWithValue("@Keyword", keyword);
                using (DbDataAdapter da = Db.Adapter(cmd))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    return dt;
                }
            }
        }
    }
}
