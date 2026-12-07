using System;
using System.IO;
using CrazyKTV_SongMgr;
using SongMgr.Tests.Support;
using Xunit;

namespace SongMgr.Tests.Media
{
    public class MediaProbeTests : IDisposable
    {
        readonly string dir = TestEnv.NewTempDir("probe");

        public void Dispose() => TestEnv.DeleteDir(dir);

        [Fact]
        public void Counts_audio_streams()
        {
            var f = MediaFixtures.Create(dir);
            Assert.Equal(1, MediaProbe.AudioStreamCount(f.one));
            Assert.Equal(2, MediaProbe.AudioStreamCount(f.two));
            Assert.Equal(3, MediaProbe.AudioStreamCount(f.three));
            Assert.Equal(0, MediaProbe.AudioStreamCount(f.empty));
        }

        [Fact]
        public void Verify_file_accepts_a_clean_file_and_rejects_a_broken_one()
        {
            var f = MediaFixtures.Create(dir);
            Assert.True(MediaProbe.VerifyFile(f.two));
            Assert.False(MediaProbe.VerifyFile(f.empty));
        }

        // The one-stream fixture's left channel is quiet (0.05) and its right channel loud (0.6): 伴唱 1 is the left
        // channel and 伴唱 2 the right one, as the player plays them, whatever 雙音軌模式 says.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void One_stream_measures_the_left_channel_for_track_1_and_the_right_for_track_2(bool trackMode)
        {
            var f = MediaFixtures.Create(dir);
            bool saved = Global.SongMgrSongTrackMode;
            try
            {
                Global.SongMgrSongTrackMode = trackMode;
                MediaProbe.SongVolumeValue left = MediaProbe.MeasureGain(f.one, 1);
                MediaProbe.SongVolumeValue right = MediaProbe.MeasureGain(f.one, 2);

                Assert.True(left.Success, left.ErrorMessage);
                Assert.True(right.Success, right.ErrorMessage);
                Assert.True(left.GainDB > right.GainDB + 10, $"left {left.GainDB} dB should need far more gain than right {right.GainDB} dB");
            }
            finally
            {
                Global.SongMgrSongTrackMode = saved;
            }
        }

        // The two-stream fixture's stream 0 is quiet (0.1) and stream 1 loud (0.7). 伴唱 1 is stream 1, or stream 0
        // with 雙音軌模式; 伴唱 2 the other one.
        [Fact]
        public void Two_streams_measure_the_whole_stream_the_player_picks()
        {
            var f = MediaFixtures.Create(dir);
            bool saved = Global.SongMgrSongTrackMode;
            try
            {
                Global.SongMgrSongTrackMode = false;
                double normal1 = MediaProbe.MeasureGain(f.two, 1).GainDB;
                double normal2 = MediaProbe.MeasureGain(f.two, 2).GainDB;
                Global.SongMgrSongTrackMode = true;
                double mode1 = MediaProbe.MeasureGain(f.two, 1).GainDB;
                double mode2 = MediaProbe.MeasureGain(f.two, 2).GainDB;

                Assert.True(normal2 > normal1 + 10, $"quiet stream 0 {normal2} dB vs loud stream 1 {normal1} dB");
                Assert.Equal(normal2, mode1);
                Assert.Equal(normal1, mode2);
            }
            finally
            {
                Global.SongMgrSongTrackMode = saved;
            }
        }

        [Fact]
        public void One_ffprobe_run_gives_the_same_streams_and_duration_as_two()
        {
            var f = MediaFixtures.Create(dir);
            foreach (string file in new[] { f.one, f.two, f.three, f.empty })
            {
                var probe = MediaProbe.StreamsAndDuration(file);
                Assert.Equal(MediaProbe.AudioStreamCount(file), probe.AudioStreams);
                Assert.Equal(MediaProbe.Duration(file), probe.Duration);
            }
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        public void A_stream_count_from_the_caller_measures_the_same_as_counting_here(int track)
        {
            var f = MediaFixtures.Create(dir);
            foreach (string file in new[] { f.one, f.two, f.three, f.empty })
            {
                MediaProbe.SongVolumeValue counted = MediaProbe.MeasureGain(file, track);
                MediaProbe.SongVolumeValue given = MediaProbe.MeasureGain(file, track, "", MediaProbe.AudioStreamCount(file));
                Assert.Equal(counted.Success, given.Success);
                Assert.Equal(counted.GainDB, given.GainDB);
                Assert.Equal(counted.ErrorMessage, given.ErrorMessage);
            }
        }

        [Fact]
        public void A_track_the_file_does_not_have_says_so()
        {
            var f = MediaFixtures.Create(dir);
            MediaProbe.SongVolumeValue v = MediaProbe.MeasureGain(f.one, 3);
            Assert.False(v.Success);
            Assert.Contains("只有 1 條音軌", v.ErrorMessage);
        }

        [Fact]
        public void A_file_without_audio_says_so()
        {
            var f = MediaFixtures.Create(dir);
            MediaProbe.SongVolumeValue v = MediaProbe.MeasureGain(f.empty, 1);
            Assert.False(v.Success);
            Assert.Contains("沒有音軌", v.ErrorMessage);
        }

        [Theory]
        [InlineData(50, 0.0, 50)]
        [InlineData(50, 12.0, 100)]
        [InlineData(30, -20.0, 10)]
        public void Library_range_pulls_volume_into_10_to_100(int baseVolume, double gain, int expected)
        {
            Assert.Equal(expected.ToString(), MediaProbe.SongVolume(baseVolume, gain, VolumeRange.Library));
        }

        [Fact]
        public void Normalize_range_keeps_quiet_songs_down_to_5()
        {
            Assert.Equal("5", MediaProbe.SongVolume(30, -20.0, VolumeRange.Normalize));
        }
    }
}
