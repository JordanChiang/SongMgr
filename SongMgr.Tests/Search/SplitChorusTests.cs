using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using CrazyKTV_SongMgr;
using Xunit;

namespace SongMgr.Tests.Search
{
    /// <summary>
    /// <see cref="SongSearchReference.SplitChorus"/> parses its patterns once and skips the marking for a singer with
    /// nothing to split; it must still split every singer exactly as marking each special name in turn did.
    /// </summary>
    public class SplitChorusTests
    {
        /// <summary>The way SplitChorus split a singer before it kept its patterns.</summary>
        private static List<string> MarkEachName(string singer, IEnumerable<string> specialNames)
        {
            string marked = singer;
            foreach (string special in specialNames.Where(s => s != ""))
            {
                marked = Regex.Replace(marked, Regex.Escape(special), "%%" + special + "%%", RegexOptions.IgnoreCase);
            }
            return Regex.Split(marked, "[&+](?=(?:[^%]*%%[^%]*%%)*(?![^%]*%%))")
                        .Select(s => Regex.Replace(s, @"%%|^\s*|\s*$", ""))
                        .ToList();
        }

        private static readonly string[] Singers =
        {
            "", " ", "周杰倫", "  周杰倫  ", "周杰倫&費玉清", "費玉清 + 周杰倫", "A&B+C", "&", "+周杰倫&",
            "Me&You", "me&you", " Me&You ", "Me&You&周杰倫", "周杰倫+ME&YOU", "Simon & Garfunkel", "simon&garfunkel+A",
            "100%", "50%&50%", "%%周杰倫%%", "a%b", "%Me&You%", "Ke$ha", "Ke$ha&周杰倫", "$1&$2",
            "A+B&C", "A+B", "AB&C", "Earth, Wind & Fire", "\t周杰倫\t", "周杰倫　",
        };

        public static IEnumerable<object[]> NameSets()
        {
            yield return new object[] { new string[0] };
            yield return new object[] { new[] { "Me&You" } };
            yield return new object[] { new[] { "Me&You", "Simon & Garfunkel", "A+B", "Earth, Wind & Fire" } };
            // More names than the static Regex cache holds, as a real 特殊歌手名稱 list has.
            yield return new object[] { Enumerable.Range(0, 31).Select(i => "S" + i + "&T").Concat(new[] { "Me&You" }).ToArray() };
            // Names the shortcut must not skip: holding "%", or starting or ending in white space.
            yield return new object[] { new[] { "50%" } };
            yield return new object[] { new[] { " 周杰倫" } };
            yield return new object[] { new[] { "周杰倫 " } };
            yield return new object[] { new[] { "周杰倫" } };
            yield return new object[] { new[] { "Ke$ha", "$1" } };
            yield return new object[] { new[] { "A+B", "A+B&C", "" } };
        }

        [Theory, MemberData(nameof(NameSets))]
        public void Splits_every_singer_as_marking_each_name_did(string[] specialNames)
        {
            var reference = new SongSearchReference(specialSingerNames: specialNames);
            foreach (string singer in Singers)
            {
                Assert.Equal(MarkEachName(singer, specialNames), reference.SplitChorus(singer));
            }
        }

        [Fact]
        public void Keeps_a_special_name_whole()
        {
            var reference = new SongSearchReference(specialSingerNames: new[] { "Me&You" });
            Assert.Equal(new[] { "Me&You", "周杰倫" }, reference.SplitChorus("ME&YOU+周杰倫"));
        }
    }
}
