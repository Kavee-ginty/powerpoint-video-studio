"""Resolve generated/supplied image libraries into native PowerPoint scene inputs."""
import argparse
import copy
import json
import math
import os
import struct
import sys
from pathlib import Path
from xml.etree import ElementTree as E


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def library(path):
    data = load(path)
    if not isinstance(data.get("assets"), list) or not data["assets"]:
        raise ValueError("Library requires a non-empty assets array")
    assets = {}
    for entry in data["assets"]:
        asset_id = entry.get("id")
        if not isinstance(asset_id, str) or not asset_id.strip():
            raise ValueError("Every asset needs a non-empty string id")
        if asset_id in assets:
            raise ValueError(f"Duplicate asset id: {asset_id}")
        asset_path = entry.get("path")
        if not isinstance(asset_path, str) or not asset_path.strip():
            raise ValueError(f"Asset {asset_id}: local path missing")
        if "://" in asset_path:
            raise ValueError(f"Asset {asset_id}: download or generate the local file first")
        absolute = Path(asset_path)
        if not absolute.is_absolute():
            absolute = path.parent / absolute
        assets[asset_id] = {"entry": entry, "file": absolute.resolve()}
    return assets


def image_info(path):
    result = {"format": path.suffix.lower().lstrip(".")}
    if path.suffix.lower() == ".png":
        with path.open("rb") as stream:
            header = stream.read(33)
        if len(header) < 33 or header[:8] != b"\x89PNG\r\n\x1a\n":
            raise ValueError("Invalid PNG header")
        width, height = struct.unpack(">II", header[16:24])
        result.update({"width": width, "height": height,
                       "alpha_channel_in_header": header[25] in (4, 6),
                       "note": "Header only; palette/transparency chunks and actual pixels are not checked."})
    elif path.suffix.lower() == ".svg":
        root = E.parse(path).getroot()
        if root.tag.rsplit("}", 1)[-1] != "svg":
            raise ValueError("SVG root missing")
        view = root.get("viewBox")
        if view:
            values = [float(v) for v in view.replace(",", " ").split()]
            if len(values) == 4:
                result.update({"width": values[2], "height": values[3]})
        external = []
        for el in root.iter():
            for attr, value in el.attrib.items():
                if attr.rsplit("}", 1)[-1] == "href" and value and not value.startswith(("#", "data:")):
                    external.append(value)
        if external:
            result["linked_resources"] = external
    return result


def check(path):
    assets = library(path)
    errors, warnings, rows = [], [], []
    for asset_id, asset in assets.items():
        entry, file = asset["entry"], asset["file"]
        row = {"id": asset_id, "path": str(file), "exists": file.is_file(),
               "role": entry.get("role"), "origin": entry.get("origin")}
        if not file.is_file():
            errors.append(f"{asset_id}: resource file missing")
        else:
            try:
                row["image"] = image_info(file)
                if row["image"].get("linked_resources"):
                    warnings.append(f"{asset_id}: SVG has linked resources; make it self-contained before embedding")
            except (ValueError, E.ParseError) as exc:
                errors.append(f"{asset_id}: {exc}")
        if not entry.get("origin"):
            warnings.append(f"{asset_id}: record source/provenance")
        rows.append(row)
    return {"passed": not errors, "assets": rows, "errors": errors, "warnings": warnings,
            "scope": "Local resource availability and basic file metadata, not visual/style review."}


def compose(library_path, scene_path, output):
    if output.exists() or output.resolve() in (library_path.resolve(), scene_path.resolve()):
        raise ValueError("Resolved scene output must be a new file")
    assets = library(library_path)
    scene = load(scene_path)
    if not isinstance(scene.get("slides"), list) or not scene["slides"]:
        raise ValueError("Scene requires a non-empty slides array")
    resolved = copy.deepcopy(scene)
    missing, used, names, instances = set(), set(), [], []
    for number, slide in enumerate(resolved["slides"], 1):
        if not isinstance(slide.get("elements", []), list):
            raise ValueError(f"Slide {number}: elements must be an array")
        slide_names = set()
        for element in slide.get("elements", []):
            name = element.get("name")
            if not isinstance(name, str) or not name.strip() or name.casefold() in slide_names:
                raise ValueError(f"Slide {number}: element names must be present and unique")
            slide_names.add(name.casefold())
            if "asset" not in element:
                if element.get("kind") in ("picture", "audio", "video") and element.get("path"):
                    file = Path(element["path"])
                    if not file.is_absolute():
                        file = (scene_path.parent / file).resolve()
                        try:
                            element["path"] = os.path.relpath(file, output.resolve().parent)
                        except ValueError:  # Different Windows volumes.
                            element["path"] = str(file)
                continue
            asset_id = element["asset"]
            if asset_id not in assets:
                missing.add(f"{asset_id}: unknown library id")
                continue
            asset = assets[asset_id]
            if not asset["file"].is_file():
                missing.add(f"{asset_id}: file missing")
                continue
            if element.get("kind", "picture") != "picture":
                raise ValueError(f"{name}: image assets require picture elements")
            for axis in ["x", "y", "w", "h"]:
                value = float(element.get(axis, float("nan")))
                if not math.isfinite(value) or (axis in ["w", "h"] and value <= 0):
                    raise ValueError(f"{name}: invalid {axis}")
            if element.get("fit", "contain") not in ["contain", "stretch"]:
                raise ValueError(f"{name}: fit must be contain or stretch")
            rotation = float(element.get("rotation", 0))
            if not math.isfinite(rotation):
                raise ValueError(f"{name}: rotation must be finite")
            try:
                image_info(asset["file"])
            except (ValueError, E.ParseError) as exc:
                raise ValueError(f"{name}: {exc}") from exc
            try:
                local_path = os.path.relpath(asset["file"], output.resolve().parent)
            except ValueError:  # Different Windows volumes.
                local_path = str(asset["file"])
            element["path"] = local_path
            element["kind"] = "picture"
            element.setdefault("fit", "contain")
            del element["asset"]
            used.add(asset_id)
            names.append(name)
            instances.append({"slide": number, "name": name, "asset": asset_id})
    if missing:
        raise ValueError("Generate or supply resources before composing: " + "; ".join(sorted(missing)))
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(resolved, indent=2, allow_nan=False) + "\n", encoding="utf-8")
    return {"output": str(output), "unique_assets": len(used), "picture_instances": len(names),
            "instances": instances, "note": "Original resource files and provenance library unchanged."}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    p = sub.add_parser("check")
    p.add_argument("library", type=Path)
    p = sub.add_parser("compose")
    p.add_argument("library", type=Path)
    p.add_argument("scene", type=Path)
    p.add_argument("output", type=Path)
    args = parser.parse_args()
    try:
        result = check(args.library) if args.command == "check" else compose(
            args.library, args.scene, args.output)
        print(json.dumps(result, indent=2))
        return 1 if result.get("passed") is False else 0
    except (ValueError, KeyError, TypeError, OSError, E.ParseError) as exc:
        print(json.dumps({"error": str(exc)}), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
