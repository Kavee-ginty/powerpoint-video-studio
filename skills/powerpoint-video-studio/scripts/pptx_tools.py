"""Portable PPTX audit, additive timed animation and SRT helpers. Python 3.10+."""
import argparse
import io
import json
import math
import posixpath
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as E

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
NS = {"p": P, "a": A, "r": R}
for prefix, uri in [("p", P), ("a", A), ("r", R), ("mc", MC),
                    ("p14", P14), ("p159", P159)]:
    E.register_namespace(prefix, uri)


def tag(ns, name):
    return "{" + ns + "}" + name


def child(parent, ns, name, **attrs):
    return E.SubElement(parent, tag(ns, name), {k: str(v) for k, v in attrs.items()})


def read_package(path):
    with zipfile.ZipFile(path) as z:
        if z.testzip():
            raise ValueError("Corrupt ZIP member")
        return {n: z.read(n) for n in z.namelist()}


def slide_parts(files):
    rels = E.fromstring(files["ppt/_rels/presentation.xml.rels"])
    mapping = {r.get("Id"): posixpath.normpath(
        posixpath.join("ppt", r.get("Target", ""))) for r in rels}
    deck = E.fromstring(files["ppt/presentation.xml"])
    return [mapping[e.get(tag(R, "id"))] for e in deck.findall("p:sldIdLst/p:sldId", NS)]


def serialize(root, original=b""):
    # Preserve namespace declarations referenced only by mc:Ignorable/Requires.
    namespaces = {}
    if original:
        for _, pair in E.iterparse(io.BytesIO(original), events=("start-ns",)):
            prefix, uri = pair
            namespaces.setdefault(prefix, uri)
            if prefix and not re.fullmatch(r"ns\d+", prefix):
                E.register_namespace(prefix, uri)
    data = E.tostring(root, encoding="utf-8", xml_declaration=True)
    missing = []
    for prefix, uri in namespaces.items():
        key = ("xmlns:" + prefix) if prefix else "xmlns"
        if prefix and (key + "=").encode() not in data:
            missing.append(f' {key}="{uri}"')
    if missing:
        start = data.find(b"<", data.find(b"?>") + 2)
        end = data.find(b">", start)
        data = data[:end] + "".join(missing).encode() + data[end:]
    return data


def audit(path):
    files = read_package(path)
    return audit_files(files)


def audit_files(files):
    errors, external = [], []
    parsed = {}
    for part, data in files.items():
        if part.endswith((".xml", ".rels")):
            try:
                parsed[part] = E.fromstring(data)
            except E.ParseError as exc:
                errors.append(f"{part}: {exc}")
    relationship_ids = {}
    for part, data in files.items():
        if not part.endswith(".rels"):
            continue
        root = parsed.get(part)
        if root is None:
            continue
        ids = set()
        if part == "_rels/.rels":
            source = ""
        else:
            parent, filename = posixpath.split(part)
            source = posixpath.join(posixpath.dirname(parent), filename[:-5])
        base = posixpath.dirname(source)
        relationship_ids[source] = ids
        for rel in root:
            rid = rel.get("Id")
            if rid in ids:
                errors.append(f"{part}: duplicate relationship {rid}")
            ids.add(rid)
            target = rel.get("Target", "")
            if rel.get("TargetMode") == "External":
                if rel.get("Type", "").rsplit("/", 1)[-1] in ("audio", "video", "media"):
                    external.append({"source": source, "target": target})
            else:
                resolved = posixpath.normpath(target.lstrip("/") if target.startswith("/")
                                             else posixpath.join(base, target.split("#")[0]))
                if resolved not in files:
                    errors.append(f"{part}: missing target {target}")
    for source, root in parsed.items():
        if not source.endswith(".xml"):
            continue
        ids = relationship_ids.get(source, set())
        for el in root.iter():
            for attr, value in el.attrib.items():
                if attr.startswith("{" + R + "}") and value and value not in ids:
                    errors.append(f"{source}: missing relationship {value}")
    summaries = []
    try:
        parts = slide_parts(files)
    except (KeyError, E.ParseError) as exc:
        parts = []
        errors.append(f"Presentation slide list cannot be read: {exc}")
    for number, part in enumerate(parts, 1):
        x = parsed.get(part)
        if x is None:
            errors.append(f"{part}: missing or invalid slide XML")
            continue
        shapes = [e.get("id") for e in x.findall(".//p:cNvPr", NS)]
        times = [e.get("id") for e in x.findall(".//p:cTn", NS)]
        if len(shapes) != len(set(shapes)):
            errors.append(f"{part}: duplicate shape IDs")
        if len(times) != len(set(times)):
            errors.append(f"{part}: duplicate timing IDs")
        for el in x.findall(".//p:spTgt", NS):
            if el.get("spid") not in shapes:
                errors.append(f"{part}: animation references missing shape {el.get('spid')}")
        for el in x.findall(".//p:tn", NS):
            if el.get("val") not in times:
                errors.append(f"{part}: missing time-node reference {el.get('val')}")
        summaries.append({"slide": number, "shapes": len(shapes), "time_nodes": len(times)})
    return {"passed": not errors, "errors": sorted(set(errors)),
            "external_media": external, "slide_count": len(summaries),
            "slides": summaries, "scope": "Package structure only; not native playback or visual review."}


def ensure_timing(x):
    timing = x.find("p:timing", NS)
    if timing is None:
        timing = child(x, P, "timing")
    root = timing.find(".//p:cTn[@nodeType='tmRoot']", NS)
    if root is None:
        tl = child(timing, P, "tnLst")
        root = child(child(tl, P, "par"), P, "cTn",
                     id=1, dur="indefinite", restart="never", nodeType="tmRoot")
        child(root, P, "childTnLst")
    seq = timing.find(".//p:cTn[@nodeType='mainSeq']", NS)
    if seq is None:
        next_id = max((int(e.get("id")) for e in x.findall(".//p:cTn", NS)), default=0) + 1
        seq = child(child(root.find("p:childTnLst", NS), P, "seq",
                          concurrent=1, nextAc="seek"), P, "cTn",
                    id=next_id, dur="indefinite", nodeType="mainSeq")
        child(seq, P, "childTnLst")
    return seq


def add_effects(x, effects, width, height):
    if not effects:
        return
    seq = ensure_timing(x)
    next_id = max(int(e.get("id")) for e in x.findall(".//p:cTn", NS)) + 1

    def ctn(parent, **attrs):
        nonlocal next_id
        node = child(parent, P, "cTn", id=next_id, **attrs)
        next_id += 1
        return node

    # Reuse the first slide-start group. A second mainSeq group waits for the
    # first group's media; a sibling outside mainSeq disappears from the native
    # animation pane. Sharing the initial group keeps absolute starts editable.
    sequence_children = seq.find("p:childTnLst", NS)
    first = sequence_children.find("p:par/p:cTn", NS)
    group = None
    if first is not None:
        for cond in first.findall("p:stCondLst/p:cond", NS):
            target = cond.find("p:tn", NS)
            if (cond.get("evt") == "onBegin" and cond.get("delay", "0") == "0"
                    and target is not None and target.get("val") == seq.get("id")):
                inner = first.find("p:childTnLst/p:par/p:cTn", NS)
                delay = inner.find("p:stCondLst/p:cond", NS) if inner is not None else None
                if delay is not None and delay.get("delay", "0") == "0":
                    group = inner.find("p:childTnLst", NS)
    if group is None:
        holder = E.Element(tag(P, "par"))
        sequence_children.insert(0, holder)
        outer = ctn(holder, fill="hold")
        condition = child(child(outer, P, "stCondLst"), P, "cond", evt="onBegin", delay=0)
        child(condition, P, "tn", val=seq.get("id"))
        inner = ctn(child(child(outer, P, "childTnLst"), P, "par"), fill="hold")
        child(child(inner, P, "stCondLst"), P, "cond", delay=0)
        group = child(inner, P, "childTnLst")
    all_shapes = x.findall(".//p:cNvPr", NS)
    for spec in effects:
        key = str(spec["shape"])
        matches = [s for s in all_shapes if s.get("name") == key or s.get("id") == key]
        if len(matches) != 1:
            raise ValueError(f"Shape {key!r} must match exactly once; found {len(matches)}")
        sid = matches[0].get("id")
        kind = spec["kind"]
        if kind not in ["fade-in", "fade-out", "appear", "disappear", "motion"]:
            raise ValueError(f"Unsupported effect: {kind}")
        start, duration = float(spec.get("start", 0)), float(spec.get("duration", .5))
        if not math.isfinite(start) or not math.isfinite(duration) or start < 0 or duration <= 0:
            raise ValueError("Effect times must be finite, with start >= 0 and duration > 0")
        ms = max(1, round(duration * 1000))
        cls = "path" if kind == "motion" else ("exit" if kind in ["fade-out", "disappear"] else "entr")
        effect = ctn(child(group, P, "par"), presetID=0 if cls == "path" else
                     (10 if kind.startswith("fade") else 1),
                     presetClass=cls, presetSubtype=0, fill="hold", nodeType="withEffect")
        child(child(effect, P, "stCondLst"), P, "cond", delay=round(start * 1000))
        children = child(effect, P, "childTnLst")

        def behavior(parent, dur, delay=None):
            bh = child(parent, P, "cBhvr")
            tn = ctn(bh, dur=dur, fill="hold")
            if delay is not None:
                child(child(tn, P, "stCondLst"), P, "cond", delay=delay)
            child(child(bh, P, "tgtEl"), P, "spTgt", spid=sid)
            return bh

        def visibility(value, delay=0):
            st = child(children, P, "set")
            bh = behavior(st, 1, delay)
            child(child(bh, P, "attrNameLst"), P, "attrName").text = "style.visibility"
            child(child(st, P, "to"), P, "strVal", val=value)

        if kind == "motion":
            if not all(math.isfinite(float(spec.get(key, 0))) for key in ("fromDx", "fromDy", "dx", "dy")):
                raise ValueError("Motion coordinates must be finite")
            motion = child(children, P, "animMotion", origin="layout", pathEditMode="relative")
            bh = behavior(motion, ms, 0)
            attrs = child(bh, P, "attrNameLst")
            child(attrs, P, "attrName").text = "ppt_x"
            child(attrs, P, "attrName").text = "ppt_y"
            child(motion, P, "from", x=round(float(spec.get("fromDx", 0)) / width * 100000),
                  y=round(float(spec.get("fromDy", 0)) / height * 100000))
            child(motion, P, "to", x=round(float(spec.get("dx", 0)) / width * 100000),
                  y=round(float(spec.get("dy", 0)) / height * 100000))
        elif kind in ["appear", "disappear"]:
            visibility("visible" if kind == "appear" else "hidden")
        else:
            if kind == "fade-in":
                visibility("visible")
            fade = child(children, P, "animEffect",
                         transition="in" if kind == "fade-in" else "out", filter="fade")
            behavior(fade, ms, 0)
            if kind == "fade-out":
                visibility("hidden", ms)


def transition(x, spec):
    existing = x.find(".//p:transition", NS)
    attrs = dict(existing.attrib) if existing is not None else {}
    for e in list(x):
        if e.tag == tag(P, "transition") or (e.tag == tag(MC, "AlternateContent")
                                             and e.find(".//p:transition", NS) is not None):
            x.remove(e)
    kind = spec["type"]
    if kind not in ["none", "fade", "morph"]:
        raise ValueError(f"Unsupported transition {kind}")
    duration = float(spec.get("duration", 1))
    if not math.isfinite(duration) or duration < 0:
        raise ValueError("Transition duration must be finite and >= 0")
    attrs.update({"advClick": "0", tag(P14, "dur"): str(round(duration * 1000))})
    if "advance" in spec:
        advance = float(spec["advance"])
        if not math.isfinite(advance) or advance <= 0:
            raise ValueError("Advance must be finite and > 0")
        attrs["advTm"] = str(round(advance * 1000))
    node = E.Element(tag(P, "transition"), attrs)
    if kind == "morph":
        alt = E.Element(tag(MC, "AlternateContent"))
        choice = child(alt, MC, "Choice", Requires="p159")
        choice.append(node)
        child(node, P159, "morph", option="byObject")
        fallback = child(child(alt, MC, "Fallback"), P, "transition", **{
            k: v for k, v in attrs.items() if not k.startswith("{")})
        child(fallback, P, "fade")
        node = alt
    elif kind == "fade":
        child(node, P, "fade")
    # Transition precedes timing and extension lists.
    pos = next((i for i, e in enumerate(x) if e.tag in [tag(P, "timing"), tag(P, "extLst")]), len(x))
    x.insert(pos, node)


def animate(source, spec_path, output):
    if output.exists() or source.resolve() == output.resolve():
        raise ValueError("Animation output must be a new file")
    files = read_package(source)
    spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    parts = slide_parts(files)
    size = E.fromstring(files["ppt/presentation.xml"]).find("p:sldSz", NS)
    width, height = int(size.get("cx")) / 12700, int(size.get("cy")) / 12700
    effects, transitions = spec.get("effects", []), spec.get("transitions", [])
    touched = {int(s["slide"]) for s in effects + transitions}
    for number in touched:
        if not 1 <= number <= len(parts):
            raise ValueError(f"Slide outside deck: {number}")
        part = parts[number - 1]
        original = files[part]
        x = E.fromstring(original)
        add_effects(x, [s for s in effects if int(s["slide"]) == number], width, height)
        for tr in transitions:
            if int(tr["slide"]) == number:
                transition(x, tr)
        files[part] = serialize(x, original)
    result = audit_files(files)
    if not result["passed"]:
        raise ValueError(json.dumps(result["errors"]))
    output.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output, "x", zipfile.ZIP_DEFLATED) as z:
        for n, data in files.items():
            z.writestr(n, data)
    return {"output": str(output), "changed_slides": sorted(touched), "audit_passed": True}


def timestamp(seconds):
    ms = round(seconds * 1000)
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f"{h:02}:{m:02}:{s:02},{ms:03}"


def wrap(text):
    words = text.split()
    text = " ".join(words)
    if len(text) <= 42:
        return text
    choices = []
    for i in range(1, len(words)):
        a, b = " ".join(words[:i]), " ".join(words[i:])
        if max(len(a), len(b)) <= 42:
            penalty = 8 if words[i - 1].lower() in ["a", "the", "to", "in", "of", "with"] else 0
            choices.append((abs(len(a) - len(b)) + penalty, a + "\n" + b))
    if not choices:
        raise ValueError(f"Cue too long for two 42-character lines: {text}")
    return min(choices, key=lambda v: v[0])[1]


def srt(source, output, video_duration=None):
    if output.exists():
        raise ValueError("Subtitle output must be new")
    if video_duration is not None and (not math.isfinite(video_duration) or video_duration <= 0):
        raise ValueError("Video duration must be finite and > 0")
    cues = json.loads(source.read_text(encoding="utf-8-sig"))["cues"]
    if not cues:
        raise ValueError("No cues")
    last, blocks, warnings = 0., [], []
    for i, cue in enumerate(cues, 1):
        start, end = float(cue["start"]), float(cue["end"])
        if not (math.isfinite(start) and math.isfinite(end) and last <= start < end):
            raise ValueError(f"Cue {i}: invalid or overlapping time")
        if round(start * 1000) >= round(end * 1000):
            raise ValueError(f"Cue {i}: duration disappears at SRT millisecond precision")
        if video_duration is not None and end > video_duration:
            raise ValueError(f"Cue {i}: exceeds video duration")
        text = wrap(cue["text"])
        if not text:
            raise ValueError(f"Cue {i}: empty text")
        if len(text.replace("\n", " ")) / (end - start) > 23:
            warnings.append(f"Cue {i}: reading rate above 23 characters/second")
        blocks.append(f"{i}\n{timestamp(start)} --> {timestamp(end)}\n{text}")
        last = end
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text("\n\n".join(blocks) + "\n", encoding="utf-8-sig")
    return {"output": str(output), "cues": len(cues), "end": last, "warnings": warnings}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    p = sub.add_parser("audit")
    p.add_argument("deck", type=Path)
    p = sub.add_parser("animate")
    p.add_argument("source", type=Path)
    p.add_argument("spec", type=Path)
    p.add_argument("output", type=Path)
    p = sub.add_parser("srt")
    p.add_argument("source", type=Path)
    p.add_argument("output", type=Path)
    p.add_argument("--video-duration", type=float)
    args = parser.parse_args()
    try:
        if args.command == "audit":
            result = audit(args.deck)
        elif args.command == "animate":
            result = animate(args.source, args.spec, args.output)
        else:
            result = srt(args.source, args.output, args.video_duration)
        print(json.dumps(result, indent=2))
        return 1 if result.get("passed") is False else 0
    except (ValueError, KeyError, OSError, E.ParseError, zipfile.BadZipFile) as exc:
        print(json.dumps({"error": str(exc)}), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
