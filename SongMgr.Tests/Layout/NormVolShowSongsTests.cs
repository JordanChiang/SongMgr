using System;
using System.Data;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using CrazyKTV_SongMgr;
using Xunit;

namespace SongMgr.Tests.Layout
{
    /// <summary>音量正規化把搜尋結果放進表格 (<see cref="NormVolView.ShowSongs"/>)。</summary>
    public class NormVolShowSongsTests
    {
        static DataTable Songs(params (string Id, string Name)[] songs)
        {
            var dt = new DataTable();
            foreach (string c in new[] { "Song_Id", "Song_Lang", "Song_SongName", "Song_Singer", "Song_Volume",
                                         "Song_Track", "Song_Path", "Song_FileName", "Song_ReplayGain" })
                dt.Columns.Add(c, c == "Song_Track" || c == "Song_Volume" ? typeof(int) : typeof(string));
            foreach (var s in songs)
                dt.Rows.Add(s.Id, "國語", s.Name, "周杰倫", 85, 2, @"D:\KTV\國語", s.Name + ".mkv", "-3.5");
            return dt;
        }

        [Fact]
        public void Each_value_goes_to_its_column()
        {
            OnStaThread(() =>
            {
                var view = new NormVolView("50");
                view.ShowSongs(Songs(("112044", "外婆")));

                DataGridViewRow row = Assert.Single(view.Grid.Rows.Cast<DataGridViewRow>());
                string Cell(string column) => row.Cells[column].Value?.ToString();
                Assert.Equal("國語", Cell(MainForm.NV_COL_LANG));
                Assert.Equal("外婆", Cell(MainForm.NV_COL_NAME));
                Assert.Equal("周杰倫", Cell(MainForm.NV_COL_SINGER));
                Assert.Equal("2", Cell(MainForm.NV_COL_TRACKDISP));
                Assert.Equal("85", Cell(MainForm.NV_COL_ORIGVOL));
                Assert.Equal("", Cell(MainForm.NV_COL_SUGVOL));
                Assert.Equal("112044", Cell(MainForm.NV_COL_SONGID));
                Assert.Equal(@"D:\KTV\國語", Cell(MainForm.NV_COL_PATH));
                Assert.Equal("外婆.mkv", Cell(MainForm.NV_COL_FILE));
                Assert.Equal("2", Cell(MainForm.NV_COL_TRACK));
                Assert.Equal("-3.5", Cell(MainForm.NV_COL_RGAIN));
                Assert.Equal(view.Grid.RowTemplate.Height, row.Height);
            });
        }

        [Fact]
        public void A_new_search_replaces_the_rows()
        {
            OnStaThread(() =>
            {
                var view = new NormVolView("50");
                view.ShowSongs(Songs(("000001", "晴天"), ("000002", "稻香")));
                view.ShowSongs(Songs(("112044", "外婆")));

                Assert.Equal(new[] { "112044" },
                    view.Grid.Rows.Cast<DataGridViewRow>().Select(r => r.Cells[MainForm.NV_COL_SONGID].Value).ToArray());

                view.ShowSongs(Songs());
                Assert.Empty(view.Grid.Rows);
            });
        }

        static void OnStaThread(Action action)
        {
            Exception failure = null;
            Thread t = new Thread(() =>
            {
                try { action(); }
                catch (Exception e) { failure = e; }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            t.Join();
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }
}

