using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using CrazyKTV_SongMgr;
using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// YouTube 我的最愛 in the real program: putting YouTube 歌曲 on a 最愛用戶's list from the 歌庫查詢 YouTube list,
    /// seeing them in that user's 我的最愛 歌庫查詢 after the songs, their 右鍵選單, 從我的最愛移除, and in 歌庫維護 ›
    /// 我的最愛 the export, import and removing the 最愛用戶. Checked in YoutubeFavorite, UltimateKtv's table.
    /// </summary>
    [Trait("Category", "EndToEnd")]
    public class YoutubeFavoriteEndToEndTests
    {
        const string VideoA = "dQw4w9WgXcQ";
        const string VideoB = "abcDEF12_-z";

        static void Arrange(AppSession app)
        {
            app.WriteSettings(6);
            app.InsertSong("100001", "國語", "周杰倫", "晴天");
            app.Execute("insert into ktv_User (User_Id, User_Name) values (@a, @b)", "0001", "小明");
            // A second user: the 最愛 drop-down starts on the first one, and picking the one shown runs no query.
            app.Execute("insert into ktv_User (User_Id, User_Name) values (@a, @b)", "0002", "小華");
            app.InsertFavorite("0001", "100001");
            YoutubeSongStore.CreateTable(app.Database);
            app.Execute("insert into YoutubeSongList (Id, Name, Url, Length, PlayCount, Volume, FileSize) values (@a, @b, @c, 221, 3, 80, 10485760)", "Y0001", "快樂崇拜", VideoA);
            app.Execute("insert into YoutubeSongList (Id, Name, Url, Length, PlayCount, Volume, FileSize) values (@a, @b, @c, 95, 0, 100, 0)", "Y0002", "小幸運", VideoB);
        }

        static List<string> YoutubeFavorites(AppSession app)
        {
            if (!CrazyKTV_SongMgr.YoutubeFavorites.TableExists(app.Database)) return new List<string>();
            using (DataTable dt = Db.GetDataTable(app.Database, "select User_Id, VideoId, Name, Length from YoutubeFavorite order by User_Id, VideoId", ""))
            {
                return dt.AsEnumerable().Select(r => r["User_Id"] + ":" + r["VideoId"] + ":" + r["Name"] + ":" + r["Length"]).ToList();
            }
        }

        [DesktopFact]
        public void 歌庫查詢_puts_YouTube_歌曲_on_我的最愛_lists_them_and_removes_them()
        {
            using (var app = new AppSession("ytfav-query"))
            {
                Arrange(app);
                app.Start();

                // YouTube 歌曲 list → 右鍵 加入我的最愛 → 小明: the table is created and the video written with its 名稱 and 長度.
                app.Choose("SongQuery_QueryType_ComboBox", "YouTube 歌曲");
                app.Click("查詢", onTab: "歌庫查詢");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 2 筆YouTube 歌曲。", 30, "the YouTube 歌曲 list");
                app.ClickRow("SongQuery_DataGridView", "Y0001");
                app.RightClickRow("SongQuery_DataGridView", "Y0001");
                app.ClickMenu("加入我的最愛", "小明");
                AppSession.WaitUntil(() => YoutubeFavorites(app).Count == 1, 20, "快樂崇拜 on 小明's 我的最愛");
                Assert.Equal(new[] { "0001:" + VideoA + ":快樂崇拜:221" }, YoutubeFavorites(app));
                Assert.Equal("已將 1 筆 YouTube 歌曲加入【小明】的我的最愛。", app.Value("SongQuery_QueryStatus_Label"));

                // The same video again is skipped.
                app.RightClickRow("SongQuery_DataGridView", "Y0001");
                app.ClickMenu("加入我的最愛", "小明");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已將 0 筆 YouTube 歌曲加入【小明】的我的最愛, 1 筆已在清單中。", 20, "the repeat to be skipped");

                app.ClickRow("SongQuery_DataGridView", "Y0002");
                app.RightClickRow("SongQuery_DataGridView", "Y0002");
                app.ClickMenu("加入我的最愛", "小明");
                AppSession.WaitUntil(() => YoutubeFavorites(app).Count == 2, 20, "小幸運 on 小明's 我的最愛");

                // 其它查詢 › 最愛 → 小明: the song, then the two videos.
                app.SelectSubTab("SongQuery_TabControl", "其它查詢", "歌曲查詢", "其它查詢");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小華");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "查無最愛歌曲,請重新查詢...", 30, "小華's empty 我的最愛");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小明");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 3 筆屬於『小明』的最愛歌曲。", 30, "小明's 我的最愛");
                app.Snap("favorite-list");

                // A downloaded video's 歌曲編號 is its YoutubeSongList 編號.
                // 右鍵 on a video: its own menu. 複製影片網址 puts its address on the clipboard.
                app.ClickRow("SongQuery_DataGridView", "Y0001");
                app.RightClickRow("SongQuery_DataGridView", "Y0001");
                app.ClickMenu("複製影片網址");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已複製影片網址: https://www.youtube.com/watch?v=" + VideoA, 20, "the address copied");

                // 從我的最愛移除 takes only that video off; the song and the other video stay.
                app.RightClickRow("SongQuery_DataGridView", "Y0001");
                app.ClickMenu("從我的最愛移除");
                app.Answer("刪除提示", "是(Y)");
                AppSession.WaitUntil(() => YoutubeFavorites(app).Count == 1, 20, "快樂崇拜 off 小明's 我的最愛");
                Assert.Equal(new[] { "0001:" + VideoB + ":小幸運:95" }, YoutubeFavorites(app));
                Assert.Equal(new[] { "0001:100001" }, app.Favorites());
            }
        }

        [DesktopFact]
        public void 我的最愛_編輯模式_edits_its_songs_and_leaves_YouTube_rows_to_their_menu()
        {
            using (var app = new AppSession("ytfav-edit"))
            {
                Arrange(app);
                using (SongLibraryStore store = SongLibraryStore.OpenFile(app.Database))
                {
                    store.AddYoutubeFavorites("0001", new[] { new YoutubeFavoriteItem(VideoA, "快樂崇拜", 221) });
                }
                app.Start();
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "資料初始化已完成。", 60, "資料初始化");

                app.SelectSubTab("SongQuery_TabControl", "其它查詢", "歌曲查詢", "其它查詢");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小華");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "查無最愛歌曲,請重新查詢...", 30, "小華's empty 我的最愛");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小明");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 2 筆屬於『小明』的最愛歌曲。", 30, "小明's 我的最愛");

                // 編輯模式 is open on a 我的最愛 list.
                AppSession.WaitUntil(() => app.IsEnabled("SongQuery_EditMode_CheckBox"), 20, "編輯模式 to be enabled");
                app.Click("編輯模式");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已進入編輯模式...", 20, "編輯模式");

                // 晴天: 男歌星 → 女歌星, saved to ktv_Song.
                app.ClickRow("SongQuery_DataGridView", "100001");
                AppSession.WaitUntil(() => app.Value("SongQuery_EditSongId_TextBox") == "100001", 20, "晴天 in the edit panel");
                app.Choose("SongQuery_EditSongSingerType_ComboBox", "女歌星");
                app.Click("套用變更(A)");
                AppSession.WaitUntil(() => SingerType(app, "100001") == "1", 30, "晴天 saved as 女歌星");

                // The video cannot be edited: picking it leaves nothing in the edit panel.
                app.ClickRow("SongQuery_DataGridView", "Y0001");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "YouTube 影片無法在編輯模式修改,請按右鍵操作...", 20, "the video to be left out");
                Assert.Equal("", app.Value("SongQuery_EditSongId_TextBox"));
                Assert.False(app.IsEnabled("SongQuery_EditApplyChanges_Button"));
                app.Snap("edit-mode-youtube-row");

                // Its own menu still takes it off the list, and only it.
                app.RightClickRow("SongQuery_DataGridView", "Y0001");
                app.ClickMenu("從我的最愛移除");
                app.Answer("刪除提示", "是(Y)");
                AppSession.WaitUntil(() => YoutubeFavorites(app).Count == 0, 20, "快樂崇拜 off 小明's 我的最愛");
                Assert.Equal(new[] { "0001:100001" }, app.Favorites());

                // 編輯模式's own menu offers 從我的最愛移除 for the song: off the list, the song stays in the 歌庫.
                app.ClickRow("SongQuery_DataGridView", "100001");
                AppSession.WaitUntil(() => app.Value("SongQuery_EditSongId_TextBox") == "100001", 20, "晴天 in the edit panel");
                app.RightClickRow("SongQuery_DataGridView", "100001");
                app.ClickMenu("從我的最愛移除");
                app.Answer("刪除提示", "是(Y)");
                AppSession.WaitUntil(() => app.Favorites().Count == 0, 20, "晴天 off 小明's 我的最愛");
                Assert.Equal(new[] { ("100001", "國語", "周杰倫", "晴天") }, app.Songs());
            }
        }

        [DesktopFact]
        public void Sorting_a_我的最愛_list_keeps_only_the_video_picked_selected()
        {
            const string First = "NotDLaaaaa1", Second = "NotDLbbbbb2";
            using (var app = new AppSession("ytfav-sort"))
            {
                Arrange(app);
                using (SongLibraryStore store = SongLibraryStore.OpenFile(app.Database))
                {
                    store.AddYoutubeFavorites("0001", new[] { new YoutubeFavoriteItem(First, "甲影片", 100, new DateTime(2026, 11, 1)), new YoutubeFavoriteItem(Second, "乙影片", 100, new DateTime(2026, 11, 2)) });
                }
                app.Start();
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "資料初始化已完成。", 60, "資料初始化");

                app.SelectSubTab("SongQuery_TabControl", "其它查詢", "歌曲查詢", "其它查詢");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小華");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "查無最愛歌曲,請重新查詢...", 30, "小華's empty 我的最愛");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小明");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 3 筆屬於『小明』的最愛歌曲。", 30, "小明's 我的最愛");

                // Neither video is downloaded, so both have an empty 歌曲編號: sorting must not select the other one too.
                app.ClickCell("SongQuery_DataGridView", "歌曲名稱", "甲影片");
                app.ClickColumnHeader("SongQuery_DataGridView", "歌曲名稱");
                app.RightClickCell("SongQuery_DataGridView", "歌曲名稱", "甲影片");
                // One row selected: the video's own menu. Two: the menu for several rows, with 從我的最愛移除 alone.
                List<string> menu = app.MenuNames();
                app.CloseMenu();
                Assert.Contains("在瀏覽器開啟", menu);
            }
        }

        [DesktopFact]
        public void Renaming_a_YouTube_歌曲_renames_it_on_every_我的最愛()
        {
            using (var app = new AppSession("ytfav-rename"))
            {
                Arrange(app);
                using (SongLibraryStore store = SongLibraryStore.OpenFile(app.Database))
                {
                    store.AddYoutubeFavorites("0001", new[] { new YoutubeFavoriteItem(VideoA, "快樂崇拜", 221), new YoutubeFavoriteItem(VideoB, "小幸運", 95) });
                    store.AddYoutubeFavorites("0002", new[] { new YoutubeFavoriteItem(VideoA, "快樂崇拜", 221) });
                }
                app.Start();
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "資料初始化已完成。", 60, "資料初始化");

                app.Choose("SongQuery_QueryType_ComboBox", "YouTube 歌曲");
                app.Click("查詢", onTab: "歌庫查詢");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 2 筆YouTube 歌曲。", 30, "the YouTube 歌曲 list");
                app.Click("編輯模式");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label").StartsWith("已進入編輯模式"), 20, "編輯模式");

                app.EditCell("SongQuery_DataGridView", "Y0001", "名稱", "Happy Worship");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已更新 Y0001 的名稱, 並更新 2 筆我的最愛。", 20, "the new 名稱 saved");
                app.Snap("renamed");

                using (DataTable dt = Db.GetDataTable(app.Database, "select Name from YoutubeSongList where Id = 'Y0001'", ""))
                {
                    Assert.Equal("Happy Worship", dt.Rows[0][0].ToString());
                }
                Assert.Equal(new[] { "0001:" + VideoB + ":小幸運:95", "0001:" + VideoA + ":Happy Worship:221", "0002:" + VideoA + ":Happy Worship:221" }, YoutubeFavorites(app));
            }
        }

        [DesktopFact]
        public void 我的最愛_重新命名_renames_a_YouTube_video_downloaded_or_not()
        {
            const string NotDownloaded = "zZz-NotDL01";
            using (var app = new AppSession("ytfav-menu-rename"))
            {
                Arrange(app);
                using (SongLibraryStore store = SongLibraryStore.OpenFile(app.Database))
                {
                    store.AddYoutubeFavorites("0001", new[] { new YoutubeFavoriteItem(VideoA, "快樂崇拜", 221, new DateTime(2026, 11, 1)), new YoutubeFavoriteItem(NotDownloaded, "還沒下載", 180, new DateTime(2026, 11, 2)) });
                    // 小華's copy of 快樂崇拜 has an older 名稱.
                    store.AddYoutubeFavorites("0002", new[] { new YoutubeFavoriteItem(NotDownloaded, "還沒下載", 180), new YoutubeFavoriteItem(VideoA, "舊名", 221) });
                }
                app.Start();
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "資料初始化已完成。", 60, "資料初始化");

                app.SelectSubTab("SongQuery_TabControl", "其它查詢", "歌曲查詢", "其它查詢");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小華");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 2 筆屬於『小華』的最愛歌曲。", 30, "小華's 我的最愛");
                app.Focus("SongQuery_FavoriteQuery_ComboBox");
                app.Choose("SongQuery_FavoriteQuery_ComboBox", "小明");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "總共查詢到 3 筆屬於『小明』的最愛歌曲。", 30, "小明's 我的最愛");

                // The video not downloaded: no 歌曲編號, so found by its 名稱. An empty 名稱 is refused in the dialog.
                app.RightClickCell("SongQuery_DataGridView", "歌曲名稱", "還沒下載");
                app.ClickMenu("重新命名");
                app.TypeInWindow("重新命名", "TextInputDialog_TextBox", "   ");
                app.ClickInWindow("重新命名", "確定");
                AppSession.WaitUntil(() => app.WindowText("重新命名", "TextInputDialog_Error_Label") == "名稱不可空白", 20, "the empty 名稱 refused");
                app.TypeInWindow("重新命名", "TextInputDialog_TextBox", "  改好的名字  ");
                app.ClickInWindow("重新命名", "確定");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已將名稱改為【改好的名字】, 更新 2 筆我的最愛。", 20, "the video renamed on both lists");
                Assert.False(app.WindowShown("重新命名"));
                Assert.True(app.HasCell("SongQuery_DataGridView", "歌曲名稱", "改好的名字"));

                // The 名稱 shown, unchanged, is still written everywhere: 小華's older copy catches up.
                app.RightClickRow("SongQuery_DataGridView", "Y0001");
                app.ClickMenu("重新命名");
                app.ClickInWindow("重新命名", "確定");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已將名稱改為【快樂崇拜】, 更新 2 筆我的最愛與 Y0001。", 20, "the same 名稱 written again");
                Assert.Contains("0002:" + VideoA + ":快樂崇拜:221", YoutubeFavorites(app));

                // The downloaded one: its YoutubeSongList row is renamed too.
                app.RightClickRow("SongQuery_DataGridView", "Y0001");
                app.ClickMenu("重新命名");
                app.TypeInWindow("重新命名", "TextInputDialog_TextBox", "新的快樂崇拜");
                app.ClickInWindow("重新命名", "確定");
                AppSession.WaitUntil(() => app.Value("SongQuery_QueryStatus_Label") == "已將名稱改為【新的快樂崇拜】, 更新 2 筆我的最愛與 Y0001。", 20, "Y0001 renamed");
                app.Snap("renamed");

                Assert.Equal(new[] { "0001:" + VideoA + ":新的快樂崇拜:221", "0001:" + NotDownloaded + ":改好的名字:180", "0002:" + VideoA + ":新的快樂崇拜:221", "0002:" + NotDownloaded + ":改好的名字:180" }, YoutubeFavorites(app));
                using (DataTable dt = Db.GetDataTable(app.Database, "select Id, Name from YoutubeSongList order by Id", ""))
                {
                    Assert.Equal(new[] { "Y0001:新的快樂崇拜", "Y0002:小幸運" }, dt.AsEnumerable().Select(r => r["Id"] + ":" + r["Name"]));
                }
            }
        }

        static string SingerType(AppSession app, string songId)
        {
            using (DataTable dt = Db.GetDataTable(app.Database, "select Song_SingerType from ktv_Song where Song_Id = '" + songId + "'", ""))
            {
                return dt.Rows.Count == 0 ? null : dt.Rows[0][0].ToString();
            }
        }

        [DesktopFact]
        public void 歌庫維護_exports_imports_and_removes_YouTube_我的最愛_with_the_user()
        {
            using (var app = new AppSession("ytfav-maint"))
            {
                Arrange(app);
                using (SongLibraryStore store = SongLibraryStore.OpenFile(app.Database))
                {
                    store.AddYoutubeFavorites("0001", new[] { new YoutubeFavoriteItem(VideoA, "快樂崇拜", 221, new DateTime(2026, 11, 1, 20, 30, 0)) });
                }
                app.Start();

                // 匯出我的最愛 writes the video as a YoutubeFavorite line.
                app.GoToTab("歌庫維護");
                app.SelectSubTab("SongMaintenance_TabControl", "我的最愛", "維護雜項", "我的最愛", "自訂語系", "FFmpeg", "資料庫結構");
                app.Click("匯出我的最愛", onTab: "歌庫維護");
                string backup = Path.Combine(app.AppDir, "SongMgr", "Backup", "Favorite.txt");
                AppSession.WaitUntil(() => File.Exists(backup) && File.ReadAllLines(backup).Any(l => l.StartsWith("YoutubeFavorite|")), 30, "Favorite.txt");
                Assert.Contains("YoutubeFavorite|0001|" + VideoA + "|221|2026-11-01 20:30:00|快樂崇拜", File.ReadAllLines(backup));
                Assert.Contains("ktv_Favorite|0001|國語|周杰倫|晴天", File.ReadAllLines(backup));

                // 匯入我的最愛 after the video was taken off brings it back, with its date.
                app.Execute("delete from YoutubeFavorite");
                app.Click("匯入我的最愛", onTab: "歌庫維護");
                app.Answer("確認提示", "是(Y)");
                AppSession.WaitUntil(() => YoutubeFavorites(app).Count == 1, 60, "the import");
                Assert.Equal(new[] { "0001:" + VideoA + ":快樂崇拜:221" }, YoutubeFavorites(app));
                Assert.Equal(new[] { "0001:100001" }, app.Favorites());
                using (DataTable dt = Db.GetDataTable(app.Database, "select CreatDate from YoutubeFavorite", ""))
                {
                    Assert.Equal(new DateTime(2026, 11, 1, 20, 30, 0), CrazyKTV_SongMgr.YoutubeFavorites.ReadDate(dt.Rows[0][0]));
                }

                // 移除 小明 removes his YouTube 我的最愛 too.
                app.SelectListItem("SongMaintenance_Favorite_ListBox", "小明");
                app.Click("移除", onTab: "歌庫維護");
                app.Answer("確認提示", "是(Y)");
                AppSession.WaitUntil(() => YoutubeFavorites(app).Count == 0, 20, "小明 and his YouTube 我的最愛 removed");
                Assert.DoesNotContain(app.Favorites(), f => f.StartsWith("0001:"));
            }
        }
    }
}
