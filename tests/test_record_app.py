"""Offline checks for capture plans. These run without browser dependencies."""
import importlib.util
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

path = Path(__file__).resolve().parents[1]/"skills/powerpoint-video-studio/scripts/record_app.py"
spec = importlib.util.spec_from_file_location("recorder", path)
rec = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rec)


def flow(**options):
    return {"url": "http://localhost:9000", "ready": "Orders",
            "steps": [{"action":"expect", "text":"Ready"}], **options}


class Recorder(unittest.TestCase):
    def test_slow_browser_start_keeps_the_opening_hold(self):
        raw = bytes([100,100,100]*4)*125 + bytes([0,255,255]*4)*10
        with patch.object(rec.subprocess, "run") as decode:
            decode.return_value.stdout = raw
            head, tail = rec.video_bounds([], 5.1)
            self.assertEqual(head, 0)
            self.assertAlmostEqual(tail, 4.96)
            with self.assertRaises(ValueError):
                rec.video_bounds([], 7.0)

    def test_missing_end_never_delivers_a_partial_video(self):
        with patch.object(rec.subprocess, "run") as decode:
            decode.return_value.stdout = bytes([100,100,100]*4)*125
            with self.assertRaises(ValueError):
                rec.video_bounds([], 5)

    def test_urls(self):
        for url in ("file:///test", "https://user:pass@example.org", "http://", "data:,x",
                    "https://example.org\\@other", "https://example.org:99999"):
            with self.subTest(url=url), self.assertRaises(ValueError):
                rec.validate(flow(url=url))
        self.assertEqual(rec.origin("https://EXAMPLE.org"), rec.origin("https://example.org:443/x"))
        self.assertNotEqual(rec.origin("http://localhost:80"), rec.origin("http://localhost:81"))

    def test_duplicate_or_invalid_views(self):
        for view in ([], ["phone", "phone"], ["tablet"], "phone"):
            with self.subTest(view=view), self.assertRaises(ValueError):
                rec.validate(flow(views=view))

    def test_preflight_before_browser_launch(self):
        for bad in [[], [{"action":"click","name":"Save"}],
                    [{"action":"evaluate","script":"x"},{"action":"expect","text":"ok"}],
                    [{"action":"expect","text":""}], [{"action":"expect","text":"ok","extra":1}]]:
            with self.subTest(steps=bad), self.assertRaises(ValueError):
                rec.validate(flow(steps=bad))

    def test_no_overwrite(self):
        with tempfile.TemporaryDirectory() as folder:
            marker = Path(folder)/"desktop.mp4"
            marker.write_bytes(b"existing")
            with self.assertRaisesRegex(ValueError, "new output"):
                rec.record(flow(),Path(folder),"msedge")
            self.assertEqual(marker.read_bytes(),b"existing")

    def test_cuts_only_inside_confirmed_still_waits(self):
        log = "freeze_start: 0\nfreeze_end: 7.5\nfreeze_start: 9.0\nfreeze_end: 12.0"
        events = [{"start":0,"end":3,"action":"type"},{"start":3,"end":9,"action":"expect"}]
        cuts = rec.idle_cuts(log,events,1)
        self.assertEqual(cuts, [(4.45,7.05)])
        self.assertEqual(rec.idle_cuts("",events,0), [])
        self.assertEqual(rec.idle_cuts(log,events[:1],0), [])

    def test_scene_preserves_order_aspect_and_final_hold(self):
        clips = [{"view":v,"clip":v+".mp4","duration":duration}
                 for v,duration in [("phone",3.7), ("desktop",5.4)]]
        slides = rec.scene(clips)["slides"]
        for c,s in zip(clips,slides,strict=True):
            shape = s["elements"][0]
            w,h = rec.SIZES[c["view"]]
            self.assertAlmostEqual(shape["w"]/shape["h"],w/h)
            self.assertAlmostEqual(shape["x"]+shape["w"]/2,480)
            self.assertEqual(shape["path"],c["clip"])
            self.assertGreater(s["duration"],c["duration"])
