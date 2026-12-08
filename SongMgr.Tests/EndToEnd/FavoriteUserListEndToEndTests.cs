using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// Which 最愛用戶 the 歌庫查詢 › 其它查詢 › 最愛 drop-down offers. User_Id 9999 is a list people keep (CrazySongEmpty.mdb
    /// ships it named by a date, UltimateKtv shows it), so it is listed; 上次播放 (####) and 今日播放 (****) are not.
    /// </summary>
    [Trait("Category", "EndToEnd")]
    public class FavoriteUserListEndToEndTests
    {
        [DesktopFact]
        public void 最愛_lists_user_9999_and_its_songs()
        {
            using (var app = new AppSession("fav-9999"))
            {
                app.WriteSettings(6);
                app.InsertSong("100001", "國語", "周杰倫", "晴天");
                app.InsertSong("100002", "國語", "周杰倫", "稻香");
                app.Execute("delete from ktv_User where User_Id = @a", "9999");
                app.Execute("insert into ktv_User (User_Id, User_Name) values (@a, @b)", "0001", "小明");
                // A second user: the 最愛 drop-down starts on the first one, and picking the one shown runs no query.
                app.Execute("insert into ktv_User (User_Id, User_Name) values (@a, @b)", "0002", "小華");
                app.Execute("insert into ktv_User (User_Id, User_Name) values (@a, @b)", "9999", "2026/3/7");
                app.InsertFavorite("0001", "100001");
                app.InsertFavorite("9999", "100001");
                app.InsertFavorite("9999", "100002");
                app.Start();

                app.SelectSubTab("SongQuery_TabControl", "其它查詢", "歌曲查詢", "其它查詢");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小華");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "查無最愛歌曲,請重新查詢...", 30, "小華's empty 我的最愛");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "2026/3/7");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 2 筆屬於『2026/3/7』的最愛歌曲。", 30, "2026/3/7's 我的最愛");
                app.Snap("favorite-9999");
            }
        }
    }
}
