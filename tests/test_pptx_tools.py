"""Behavioral checks for additive animation, package auditing and caption output."""
import importlib.util
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as E

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("pptx_tools", ROOT / "skills/powerpoint-video-studio/scripts/pptx_tools.py")
tools = importlib.util.module_from_spec(spec)
spec.loader.exec_module(tools)


def package():
    p, r, pkg = tools.P, tools.R, tools.PKG
    return {
        "ppt/presentation.xml": f'<p:presentation xmlns:p="{p}" xmlns:r="{r}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>'.encode(),
        "ppt/_rels/presentation.xml.rels": f'<Relationships xmlns="{pkg}"><Relationship Id="rId1" Type="{r}/slide" Target="slides/slide1.xml"/></Relationships>'.encode(),
        "ppt/slides/slide1.xml": f'<p:sld xmlns:p="{p}" xmlns:a="{tools.A}" xmlns:r="{r}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Actor"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>'.encode(),
        "ppt/media/keep.bin": bytes(range(256)),
    }


class PackageTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source = self.root / "source.pptx"
        self.spec = self.root / "effects.json"
        self.output = self.root / "candidate.pptx"
        self.files = package()
        self.save()

    def save(self):
        with zipfile.ZipFile(self.source, "w") as z:
            for path, data in self.files.items():
                z.writestr(path, data)

    def animate(self, **spec):
        self.spec.write_text(json.dumps(spec))
        return tools.animate(self.source, self.spec, self.output)

    def test_all_effects_preserve_original_and_unrelated_parts(self):
        original = self.source.read_bytes()
        effects = [{"slide": 1, "shape": "Actor", "kind": k, "start": n, "duration": .25}
                   for n, k in enumerate(["fade-in", "fade-out", "appear", "disappear", "motion"])]
        self.animate(effects=effects)
        self.assertTrue(tools.audit(self.output)["passed"])
        self.assertEqual(self.source.read_bytes(), original)
        out = tools.read_package(self.output)
        for key in self.files.keys() - {"ppt/slides/slide1.xml"}:
            self.assertEqual(out[key], self.files[key])

    def test_second_pass_keeps_existing_effects_and_unique_ids(self):
        self.animate(effects=[{"slide": 1, "shape": "Actor", "kind": "fade-in"}])
        self.spec.write_text(json.dumps({"effects": [{"slide": 1, "shape": "Actor", "kind": "motion", "fromDx": 180, "dx": 0}]}))
        out = self.root / "second.pptx"
        tools.animate(self.output, self.spec, out)
        x = E.fromstring(tools.read_package(out)["ppt/slides/slide1.xml"])
        self.assertEqual(len(x.findall(".//p:animEffect", tools.NS)), 1)
        self.assertEqual(len(x.findall(".//p:animMotion", tools.NS)), 1)
        self.assertTrue(tools.audit(out)["passed"])

    def test_return_motion_uses_offsets_in_slide_coordinates(self):
        self.animate(effects=[{"slide": 1, "shape": "Actor", "kind": "motion", "fromDx": 180, "fromDy": 54, "dx": 0, "dy": 0}])
        x = E.fromstring(tools.read_package(self.output)["ppt/slides/slide1.xml"])
        motion = x.find(".//p:animMotion", tools.NS)
        self.assertEqual(motion.find("p:from", tools.NS).attrib, {"x": "18750", "y": "10000"})
        self.assertEqual(motion.find("p:to", tools.NS).attrib, {"x": "0", "y": "0"})

    def test_transitions_and_advance(self):
        for kind in ["none", "fade", "morph"]:
            with self.subTest(kind=kind):
                self.output = self.root / (kind + ".pptx")
                self.animate(transitions=[{"slide": 1, "type": kind, "duration": .6, "advance": 4}])
                self.assertTrue(tools.audit(self.output)["passed"])
                x = E.fromstring(tools.read_package(self.output)["ppt/slides/slide1.xml"])
                self.assertEqual(x.find(".//p:transition", tools.NS).get("advTm"), "4000")

    def test_invalid_effect_does_not_write_output(self):
        for changes in [{"shape": "missing"}, {"slide": 2}, {"kind": "spin"}, {"start": -1}, {"duration": 0}, {"dx": float("nan"), "kind": "motion"}, {"fromDx": float("inf"), "kind": "motion"}]:
            with self.subTest(changes=changes):
                with self.assertRaises(ValueError):
                    self.animate(effects=[{"slide": 1, "shape": "Actor", "kind": "fade-in", **changes}])
                self.assertFalse(self.output.exists())

    def test_duplicate_shape_and_timing_ids_are_reported(self):
        self.files["ppt/slides/slide1.xml"] = self.files["ppt/slides/slide1.xml"].replace(b'id="2"', b'id="1"')
        self.save()
        self.assertFalse(tools.audit(self.source)["passed"])

    def test_missing_relationship_target_is_reported(self):
        self.files["ppt/slides/_rels/slide1.xml.rels"] = f'<Relationships xmlns="{tools.PKG}"><Relationship Id="rId8" Type="{tools.R}/image" Target="../media/missing.png"/></Relationships>'.encode()
        self.save()
        self.assertIn("missing target", str(tools.audit(self.source)["errors"]))

    def test_referenced_relationship_missing_entire_rels_part(self):
        self.files["ppt/slides/slide1.xml"] = self.files["ppt/slides/slide1.xml"].replace(b'<p:sp>', b'<p:sp r:embed="rId99">')
        self.save()
        self.assertFalse(tools.audit(self.source)["passed"])

    def test_external_media_reported(self):
        self.files["ppt/slides/_rels/slide1.xml.rels"] = f'<Relationships xmlns="{tools.PKG}"><Relationship Id="rId8" Type="{tools.R}/video" Target="https://example.com/movie.mp4" TargetMode="External"/></Relationships>'.encode()
        self.save()
        result = tools.audit(self.source)
        self.assertTrue(result["passed"])
        self.assertEqual(len(result["external_media"]), 1)

    def test_invalid_xml_outside_relationships_is_reported(self):
        self.files["ppt/theme/theme1.xml"] = b'<broken'
        self.save()
        self.assertFalse(tools.audit(self.source)["passed"])

    def test_audit_failure_does_not_leave_candidate(self):
        self.files["ppt/slides/slide1.xml"] = self.files["ppt/slides/slide1.xml"].replace(b'id="2"', b'id="1"')
        self.save()
        with self.assertRaises(ValueError):
            self.animate()
        self.assertFalse(self.output.exists())

    def test_namespace_declarations_and_media_preserved(self):
        x = self.files["ppt/slides/slide1.xml"].replace(b'<p:sld ', f'<p:sld xmlns:custom="urn:test:custom" xmlns:mc="{tools.MC}" mc:Ignorable="custom" '.encode())
        self.files["ppt/slides/slide1.xml"] = x
        self.save()
        self.animate(effects=[{"slide": 1, "shape": "Actor", "kind": "appear"}])
        result = tools.read_package(self.output)["ppt/slides/slide1.xml"]
        self.assertIn(b'xmlns:custom="urn:test:custom"', result)

    def test_output_overwrite_refused(self):
        with self.assertRaises(ValueError):
            self.output = self.source
            self.animate()


class CaptionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source = self.root / "cues.json"
        self.output = self.root / "captions.srt"

    def srt(self, cues, duration=10):
        self.source.write_text(json.dumps({"cues": cues}), encoding="utf-8-sig")
        return tools.srt(self.source, self.output, duration)

    def test_utf8_wrapping_and_millisecond_carry(self):
        result = self.srt([{"start": 59.9996, "end": 64, "text": "A café with a longer description that should wrap into two lines."}], 65)
        self.assertEqual(result["cues"], 1)
        data = self.output.read_text(encoding="utf-8-sig")
        self.assertIn("00:01:00,000", data)
        self.assertIn("café", data)
        self.assertTrue(all(len(s) <= 42 for s in data.splitlines()[2:]))

    def test_invalid_cues_do_not_write_output(self):
        for cue in [{"start": -1, "end": 2, "text": "x"}, {"start": 1, "end": 1.0001, "text": "x"}, {"start": 1, "end": 20, "text": "x"}, {"start": 1, "end": 2, "text": " "}, {"start": 1, "end": float("nan"), "text": "x"}, {"start": 1, "end": 2, "text": "longword" * 30}]:
            with self.subTest(cue=cue):
                with self.assertRaises(ValueError):
                    self.srt([cue])
                self.assertFalse(self.output.exists())

    def test_overlap_refused(self):
        with self.assertRaises(ValueError):
            self.srt([{"start": 0, "end": 2, "text": "one"}, {"start": 1, "end": 3, "text": "two"}])

    def test_nonfinite_video_duration_rejected(self):
        with self.assertRaises(ValueError):
            self.srt([{"start": 0, "end": 1, "text": "one"}], float("nan"))

    def test_fast_caption_warns_and_overwrite_refused(self):
        result = self.srt([{"start": 0, "end": .1, "text": "Quick words"}])
        self.assertTrue(result["warnings"])
        with self.assertRaises(ValueError):
            self.srt([{"start": 0, "end": 2, "text": "next"}])


if __name__ == "__main__":
    unittest.main()
