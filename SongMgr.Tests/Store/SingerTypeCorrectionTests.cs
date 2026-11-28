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
    /// 加歌 corrects a 歌庫歌手 whose 歌手類別 is still provisional (其他 / 新進歌星) once one of their own songs states
    /// the real type: <see cref="SongLibraryStore.UpdateSingerType"/> rewrites only that singer's Singer_Type.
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

        [Fact]
        public void An_unknown_singer_changes_nothing()
        {
            using (SongLibraryStore store = SongLibraryStore.Open(SingerTable.Library))
            {
                Assert.Equal(0, store.UpdateSingerType(SingerTable.Library, "沒這個人", "1"));
            }

            Assert.Equal(new Dictionary<string, string> { ["潘姵莉"] = "7", ["蔡依林"] = "1" }, Singers());
        }
    }
}
