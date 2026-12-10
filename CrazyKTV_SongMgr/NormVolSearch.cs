using System.Collections.Generic;
using System.Data;
using System.Data.Common;
using System.Linq;

namespace CrazyKTV_SongMgr
{
    /// <summary>
    /// 音量正規化分頁的搜尋：依 <see cref="SearchType"/> 和關鍵字從 ktv_Song 取出要分析的歌曲。
    /// </summary>
    public static class NormVolSearch
    {
        /// <summary>搜尋方式，順序和分頁上的下拉選單一樣。</summary>
        public enum SearchType { Singer = 0, SongName = 1, Mandarin = 2, Taiwanese = 3, OtherLang = 4, All = 5 }

        /// <summary>歌手和歌名搜尋一定要有關鍵字，語言 (國語、台語、其他) 的關鍵字可有可無，有的話比對歌名
        /// (找歌手已經有「歌手」可選)；全部歌曲不看關鍵字。</summary>
        public static bool NeedsKeyword(SearchType type) => type == SearchType.Singer || type == SearchType.SongName;

        /// <summary>實際拿去比對的關鍵字：原字和它的半形、全形，和歌庫查詢一樣 (「F4」也找得到「Ｆ４」)。</summary>
        public static List<string> Keywords(string keyword) =>
            string.IsNullOrEmpty(keyword) ? new List<string>() : SongSearch.WithWidthForms(new[] { keyword });

        /// <summary>
        /// 歌手或歌名含有任一個關鍵字 (不分大小寫) 的條件，關鍵字是參數 @Keyword0、@Keyword1…。不用 LIKE：
        /// Jet 4.0 的 LIKE 和文字比對的 InStr 遇到帶濁點的片假名 (ガ、ド、パ…) 會回報「記憶體不足」，
        /// 有日文歌的歌庫一搜就失敗；二進位比對的 InStr 沒有這個問題，關鍵字裡的 % _ [ 也照字面找。
        /// </summary>
        public static string ContainsAny(string column, int keywordCount) =>
            "(" + string.Join(" or ", Enumerable.Range(0, keywordCount).Select(i => "InStr(1,LCase(" + column + "),LCase(@Keyword" + i + "),0) <>0")) + ")";

        public static string Sql(SearchType type, int keywordCount)
        {
            string where;
            switch (type)
            {
                case SearchType.Singer:    where = "WHERE " + ContainsAny("Song_Singer", keywordCount) + " "; break;
                case SearchType.SongName:  where = "WHERE " + ContainsAny("Song_SongName", keywordCount) + " "; break;
                case SearchType.Mandarin:  where = "WHERE Song_Lang = '國語' "; break;
                case SearchType.Taiwanese: where = "WHERE Song_Lang = '台語' "; break;
                case SearchType.OtherLang: where = "WHERE Song_Lang NOT IN ('國語', '台語') "; break;
                default:                   where = ""; break;
            }
            if (keywordCount > 0 && !NeedsKeyword(type) && type != SearchType.All)
                where += "AND " + ContainsAny("Song_SongName", keywordCount) + " ";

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
            List<string> keywords = type == SearchType.All ? new List<string>() : Keywords((keyword ?? "").Trim());
            string sql = Sql(type, keywords.Count);
            using (DbConnection conn = Db.Open(databaseFile))
            using (DbCommand cmd = Db.Command(sql, conn))
            {
                // OleDb 依出現順序對應參數：每個條件只出現一次，照編號加入即可。
                for (int i = 0; i < keywords.Count; i++) cmd.Parameters.AddWithValue("@Keyword" + i, keywords[i]);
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
