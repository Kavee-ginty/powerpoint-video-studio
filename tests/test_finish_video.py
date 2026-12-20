from pathlib import Path
import sys
import tempfile
import unittest
import subprocess

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/powerpoint-video-studio/scripts"))
import finish_video as video


class FinishTests(unittest.TestCase):
    def test_shift_rollover(self):
        text = "1\n00:59:59,200 --> 01:00:00,100\n00:00:02,000\n"
        self.assertEqual(video.shift_srt(text),
                         "1\n01:00:00,200 --> 01:00:01,100\n00:00:02,000\n")

    def test_preserve_existing_files(self):
        with tempfile.TemporaryDirectory() as temp:
            target = Path(temp) / "video.mp4"
            target.touch()
            with self.assertRaises(FileExistsError):
                video.finish(target, target)
            other = target.with_name("other.mp4")
            other.with_suffix(".srt").touch()
            with self.assertRaises(FileExistsError):
                video.finish(target, other, captions=target.with_suffix(".srt"))

    def test_render(self):
        try:
            ff = video.executable()
        except SystemExit:
            self.skipTest("FFmpeg unavailable")
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            source = root / "source.mp4"
            music = root / "music.wav"
            subprocess.run([ff, "-v", "error", "-f", "lavfi", "-i",
                            "color=white:size=96x64:rate=30:duration=1", str(source)], check=True)
            subprocess.run([ff, "-v", "error", "-f", "lavfi", "-i",
                            "sine=duration=5", str(music)], check=True)
            for bed in (None, music):
                out = root / ("sound.mp4" if bed else "silent.mp4")
                video.finish(source, out, music=bed)
                duration, audio = video.inspect_video(ff, out)
                self.assertAlmostEqual(duration, 4.5, delta=.05)
                self.assertEqual(audio, bool(bed))
                frames = subprocess.check_output([ff, "-v", "error", "-i", str(out),
                    "-vf", "scale=1:1", "-pix_fmt", "gray", "-f", "rawvideo", "-"])
                self.assertLess(frames[0], frames[15])
                self.assertLess(frames[15], frames[30])
                self.assertGreater(frames[80], frames[110])
                self.assertGreater(frames[110], frames[-1])
