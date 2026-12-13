"""Portable regression checks for resource resolution; no PowerPoint required."""
import importlib.util
import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("scene_assets",
    ROOT / "skills/powerpoint-video-studio/scripts/scene_assets.py")
assets = importlib.util.module_from_spec(spec)
spec.loader.exec_module(assets)
SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100"><rect width="200" height="100" fill="#2866AA"/></svg>'


class AssetScenes(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        (self.root / "actor.svg").write_text(SVG)
        self.library = self.root / "library.json"
        self.scene = self.root / "scene.json"
        self.output = self.root / "nested/resolved.json"
        self.write_library([{"id": "actor", "path": "actor.svg",
                             "origin": {"kind": "provided"}}])

    def write_library(self, rows):
        self.library.write_text(json.dumps({"assets": rows}))

    def write_scene(self, elements):
        self.scene.write_text(json.dumps({"width": 960, "height": 540,
            "slides": [{"duration": 5, "elements": elements}]}))

    def actor(self, name, **extra):
        return {"asset": "actor", "name": name, "x": 20, "y": 20,
                "w": 100, "h": 100, **extra}

    def test_independent_instances_and_layer_order(self):
        self.write_scene([self.actor("Actor-1"), self.actor("Actor-2",
                          flipHorizontal=True, rotation=90)])
        before = self.library.read_bytes()
        report = assets.compose(self.library, self.scene, self.output)
        elements = json.loads(self.output.read_text())["slides"][0]["elements"]
        self.assertEqual([e["name"] for e in elements], ["Actor-1", "Actor-2"])
        self.assertEqual(report["unique_assets"], 1)
        self.assertEqual(report["picture_instances"], 2)
        self.assertTrue(elements[1]["flipHorizontal"])
        self.assertEqual(elements[1]["rotation"], 90)
        self.assertEqual((self.output.parent/elements[0]["path"]).resolve(),
                         (self.root/"actor.svg").resolve())
        self.assertEqual(before, self.library.read_bytes())

    def test_all_missing_resources_reported_without_partial_output(self):
        self.write_library([{"id": "actor", "path": "missing.svg"}])
        self.write_scene([self.actor("A"), self.actor("B", asset="other")])
        with self.assertRaisesRegex(ValueError, "actor.*other"):
            assets.compose(self.library, self.scene, self.output)
        self.assertFalse(self.output.exists())

    def test_duplicate_asset_ids_rejected(self):
        self.write_library([{"id": "actor", "path": "actor.svg"}]*2)
        with self.assertRaisesRegex(ValueError, "Duplicate"):
            assets.check(self.library)

    def test_duplicate_instance_names_rejected(self):
        self.write_scene([self.actor("Actor"), self.actor("actor")])
        with self.assertRaisesRegex(ValueError, "unique"):
            assets.compose(self.library, self.scene, self.output)

    def test_source_overwrite_rejected(self):
        self.write_scene([self.actor("A")])
        with self.assertRaisesRegex(ValueError, "new file"):
            assets.compose(self.library, self.scene, self.scene)

    def test_missing_and_linked_files_reported(self):
        (self.root/"actor.svg").write_text(
            '<svg xmlns="http://www.w3.org/2000/svg"><image href="missing.png"/></svg>')
        report = assets.check(self.library)
        self.assertTrue(report["warnings"])
        self.write_library([{"id": "actor", "path": "absent.png"}])
        self.assertFalse(assets.check(self.library)["passed"])

    def test_negative_dimensions_rejected(self):
        self.write_scene([self.actor("A", w=-1)])
        with self.assertRaisesRegex(ValueError, "invalid w"):
            assets.compose(self.library, self.scene, self.output)

    def test_non_asset_elements_are_preserved(self):
        title = {"kind": "text", "name": "Title", "text": "Scenario"}
        self.write_scene([title, self.actor("A")])
        assets.compose(self.library, self.scene, self.output)
        self.assertEqual(json.loads(self.output.read_text())["slides"][0]["elements"][0], title)

    def test_relocated_scene_keeps_local_media_paths_working(self):
        media = self.root / "recording.mp4"
        media.write_bytes(b"fixture")
        self.write_scene([{"kind": "video", "name": "Recording", "path": "recording.mp4"}, self.actor("A")])
        assets.compose(self.library, self.scene, self.output)
        e = json.loads(self.output.read_text())["slides"][0]["elements"][0]
        self.assertEqual((self.output.parent / e["path"]).resolve(), media.resolve())


if __name__ == "__main__":
    unittest.main()
