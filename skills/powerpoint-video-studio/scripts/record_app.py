"""Record a reviewed browser demo and produce a PowerPoint Compose scene."""
import argparse
import json
import os
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import monotonic
from urllib.parse import urlsplit

SIZES = {"desktop": (1280, 720), "phone": (390, 844)}
FIELDS = {"click": {"name"}, "type": {"label", "value"}, "select": {"label", "value"},
          "expect": {"text"}, "scroll": {"text"}}


def origin(url):
    loc = urlsplit(url)
    if (loc.scheme not in ("http", "https") or not loc.hostname or loc.username is not None
            or "\\" in url or any(c.isspace() for c in url)):
        raise ValueError("Use an HTTP(S) app URL without credentials")
    return loc.scheme, loc.hostname.encode("idna").decode(), loc.port or (443 if loc.scheme == "https" else 80)


def validate(spec):
    if not isinstance(spec, dict) or set(spec) - {"url", "views", "ready", "steps", "highlight", "trimIdle"}:
        raise ValueError("Unexpected workflow fields")
    for key in ("url", "ready"):
        if not isinstance(spec.get(key), str) or not spec[key].strip():
            raise ValueError(f"Missing {key}")
    origin(spec["url"])
    views = spec.get("views", ["desktop"])
    if (not isinstance(views, list) or not views or any(v not in SIZES for v in views)
            or len(set(views)) != len(views)):
        raise ValueError("Choose desktop and/or phone once each")
    if any(type(spec.get(k, True)) is not bool for k in ("highlight", "trimIdle")):
        raise ValueError("highlight and trimIdle must be booleans")
    steps = spec.get("steps")
    if not isinstance(steps, list) or not steps:
        raise ValueError("Provide a nonempty list of steps")
    for i, s in enumerate(steps, 1):
        action = s.get("action") if isinstance(s, dict) else None
        if action not in FIELDS:
            raise ValueError(f"Unknown action at step {i}")
        allowed = FIELDS[action] | {"action"} | ({"role"} if action == "click" else set())
        if set(s) - allowed or any(not isinstance(s.get(k), str) or not s[k].strip()
                                   for k in FIELDS[action]):
            raise ValueError(f"Check fields at step {i}")
        if action == "click" and s.get("role", "button") not in (
                "button", "link", "tab", "checkbox", "radio", "menuitem", "option", "switch"):
            raise ValueError(f"Unsupported role at step {i}")
    if steps[-1]["action"] != "expect":
        raise ValueError("End the workflow with an expect step")


# An overlay indicates the actual control, including on touch layouts.
CUE = """el => {
  const r=el.getBoundingClientRect(), mark=document.createElement('div');
  Object.assign(mark.style,{position:'fixed',zIndex:2147483647,pointerEvents:'none',
    left:(r.left+r.width/2-16)+'px',top:(r.top+r.height/2-16)+'px',
    width:'32px',height:'32px',boxSizing:'border-box',borderRadius:'50%',
    border:'3px solid #1265e5',background:'#77bfff66'});
  document.body.append(mark);
  mark.animate([{transform:'scale(.5)'},{transform:'scale(1.35)',opacity:0}],550);
  setTimeout(()=>mark.remove(),540)
}"""


def perform(page, step, highlight, phone):
    action = step["action"]
    if action in ("expect", "scroll"):
        target = page.get_by_text(step["text"], exact=True)
        target.wait_for(state="visible")
        if action == "scroll":
            target.scroll_into_view_if_needed()
            page.wait_for_timeout(550)
        elif not target.evaluate("""el => {
            const r=el.getBoundingClientRect();
            return r.bottom>0 && r.top<innerHeight && r.left<innerWidth && r.right>0
        }"""):
            raise ValueError("Expected result is offscreen. Add a scroll step.")
        return
    if action == "click":
        target = page.get_by_role(step.get("role", "button"), name=step["name"], exact=True)
    elif action == "select":
        target = page.get_by_role("combobox", name=step["label"], exact=True)
    else:
        target = page.get_by_label(step["label"], exact=True)
    target.scroll_into_view_if_needed()
    if action == "type" and not target.evaluate("""el =>
        (el.tagName==='TEXTAREA' || (el.tagName==='INPUT' &&
        ['text','search','number','email','tel','url'].includes(el.type))) &&
        !/password|one-time-code|cc-/i.test(el.autocomplete)"""):
        raise ValueError("Only ordinary demo text fields can be typed")
    if not phone:
        target.hover()
    if highlight:
        target.evaluate(CUE)
        page.wait_for_timeout(180)
    if action == "select":
        target.select_option(label=step["value"])
    else:
        target.tap() if phone else target.click()
        if action == "type":
            target.fill("")
            target.press_sequentially(step["value"], delay=85)
            if target.input_value() != step["value"]:
                raise ValueError("Demo field did not retain the typed value")
    page.wait_for_timeout(550)


def sync_mark(page, color):
    # Bookend the workflow with temporary slates to measure the video clock.
    marker = page.evaluate_handle("""color => {
      const node=document.createElement('div');
      node.style.cssText='position:fixed;inset:0;z-index:2147483647;pointer-events:none';
      node.style.background=color;
      document.documentElement.appendChild(node);
      return node;
    }""", color)
    page.wait_for_timeout(1000)
    if color == "#ff00ff":
        marker.evaluate("mark => mark.remove()")
    marker.dispose()


def run_flow(browser, spec, mode, temp):
    from playwright.sync_api import Error

    width, height = SIZES[mode]
    size = {"width": width, "height": height}
    phone = mode == "phone"
    ctx = browser.new_context(viewport=size, record_video_size=size, record_video_dir=temp,
                              is_mobile=phone, has_touch=phone, accept_downloads=False,
                              service_workers="block")
    page = ctx.new_page()
    page.set_default_timeout(10000)
    allowed = origin(spec["url"])
    blocked = []

    def guard(route):
        req = route.request
        if req.is_navigation_request():
            try:
                if req.frame.page != page or (req.frame == page.main_frame and origin(req.url) != allowed):
                    raise ValueError()
            except (ValueError, Error):
                blocked.append(True)
                route.abort()
                return
        route.continue_()

    def check():
        if blocked or len(ctx.pages) != 1 or origin(page.url) != allowed:
            raise ValueError("Workflow left the single app page")

    ctx.route("**/*", guard)
    ctx.on("page", lambda other: blocked.append(True))
    def dismiss(dialog):
        blocked.append(True)
        dialog.dismiss()

    ctx.on("dialog", dismiss)
    page.on("download", lambda download: blocked.append(True))
    events = []
    try:
        response = page.goto(spec["url"], wait_until="domcontentloaded", timeout=25000)
        check()
        if not response or not response.ok:
            raise ValueError("App failed to load")
        page.get_by_text(spec["ready"], exact=True).wait_for()
        check()
        sync_mark(page, "#ff00ff")
        ready = monotonic()
        page.wait_for_timeout(1100)
        for i, step in enumerate(spec["steps"], 1):
            check()
            start = monotonic() - ready
            try:
                perform(page, step, spec.get("highlight", True), phone)
                check()
            except Exception:
                raise ValueError(f"{mode} step {i} ({step['action']}) failed. Check the target, "
                                 "field type, app origin and visible state before retrying.") from None
            events.append({"step": i, "action": step["action"], "start": start, "end": monotonic()-ready})
        page.wait_for_timeout(1350)
        check()
        # Verify that the result remains visible after the reading pause.
        perform(page, spec["steps"][-1], False, phone)
        active = monotonic() - ready
        sync_mark(page, "#00ffff")
    finally:
        ctx.close()
    return page.video.path(), active, events

def idle_cuts(log, events, offset):
    """Intersect near-static video spans with explicit result waits only."""
    cuts = []
    frozen = None
    for kind, val in re.findall(r"freeze_(start|end): ([0-9.]+)", log):
        if kind == "start":
            frozen = float(val)
        elif frozen is not None:
            for e in events:
                if e["action"] != "expect":
                    continue
                left = max(e["start"] + offset, frozen) + .45
                right = min(e["end"] + offset, float(val)) - .45
                if right - left >= .8:
                    cuts.append((left, right))
            frozen = None
    return cuts


def video_bounds(cmd, active):
    # Playwright WebM can have variable startup/teardown padding. Decode
    # normalized 25 fps frames on the same timeline as the final encode.
    data = subprocess.run(cmd + ["-loglevel", "error", "-vf", "fps=25,scale=2:2",
                                 "-pix_fmt", "rgb24", "-f", "rawvideo", "-"],
                          check=True, capture_output=True, timeout=300).stdout
    starts, ends = [], []
    for i in range(0, len(data), 12):
        r,g,b = (sum(data[i+j:i+12:3])/4 for j in range(3))
        if r>225 and g<35 and b>225:
            starts.append(i//12)
        if r<35 and g>225 and b>225:
            ends.append(i//12)
    if len(ends)<2:
        raise ValueError("Could not identify the end of the browser recording")
    # Only use the final contiguous cyan run. A cyan app screen earlier
    # in the workflow must never truncate the capture.
    end = ends[-1]
    for i in reversed(ends[:-1]):
        if i != end-1:
            break
        end = i
    tail = (end-1)/25
    # Under load video capture may start after the opening slate. Anchor
    # the start to the closing slate in that case, leaving the first hold.
    head = (starts[-1]+2)/25 if starts else max(0, tail-active)
    if abs(tail-head-active)>.75:
        raise ValueError("Browser video clock differs from the workflow. Inspect and retry.")
    return head, tail


def encode(ff, source, dest, mode, active, events, trim):
    exe = ff.get_ffmpeg_exe()
    _, length = ff.count_frames_and_secs(str(source))
    cuts = []
    cmd = [exe, "-nostdin", "-hide_banner", "-i", str(source)]
    head, tail = video_bounds(cmd, active)
    offset = head
    if trim and any(e["action"] == "expect" and e["end"]-e["start"] > 1.7 for e in events):
        scan = subprocess.run(cmd + ["-vf", "freezedetect=n=-60dB:d=1.5", "-an", "-f", "null", "-"],
                              capture_output=True, check=True, timeout=300)
        cuts = idle_cuts(scan.stderr.decode(errors="replace"), events, offset)
    keep = [f"between(t,{head:.5f},{tail:.5f})"] + [f"not(between(t,{a:.5f},{b:.5f}))" for a,b in cuts]
    filters = "fps=25,select='" + "*".join(keep) + "',setpts=N/(25*TB)"
    subprocess.run(cmd + ["-loglevel", "error", "-vf", filters, "-an", "-c:v", "libx264",
                          "-pix_fmt", "yuv420p", "-crf", "16", "-movflags", "+faststart",
                          "-n", str(dest)], check=True, capture_output=True, timeout=600)
    frames = ff.read_frames(str(dest))
    info = next(frames)
    duration = sum(1 for _ in frames) / info["fps"]

    def edited(t):
        t += offset
        return round(max(0, t-head-sum(max(0, min(t, b)-a) for a,b in cuts)), 3)

    for e in events:
        e.update(start=edited(e["start"]), end=edited(e["end"]))
    if info["size"] != SIZES[mode] or duration < events[-1]["end"] + .6:
        raise ValueError("Unexpected clip dimensions or truncated result")
    return {"clip": dest.name, "view": mode, "duration": round(duration, 3),
            "sourceSeconds": length, "trimStart": round(head, 3), "trimEnd": round(length-tail, 3),
            "idleCuts": [[round(a, 3), round(b, 3)] for a,b in cuts], "steps": events}


def scene(clips):
    slides = []
    for clip in clips:
        w, h = SIZES[clip["view"]]
        width = 540*w/h
        slides.append({"duration": clip["duration"]+.15, "background": "#E3E9E7",
                       "transition": {"type": "fade" if slides else "none", "duration": .35},
                       "elements": [{"kind": "video", "name": "Capture-" + clip["view"],
                                     "path": clip["clip"], "volume": 0, "start": 0,
                                     "x": (960-width)/2, "y": 0, "w": width, "h": 540}]})
    return {"width": 960, "height": 540, "slides": slides}


def record(spec, out, channel):
    validate(spec)
    if out.exists():
        raise ValueError("Choose a new output directory")
    os.environ.setdefault("PLAYWRIGHT_BROWSERS_PATH", "0")
    try:
        import imageio_ffmpeg as ff
        from playwright.sync_api import sync_playwright, Error
    except ImportError:
        raise ValueError("Install the optional recorder dependencies per references/browser-recording.md")
    out.parent.mkdir(parents=True, exist_ok=True)
    clips = []
    with TemporaryDirectory(dir=out.parent) as work:
        temp = Path(work)
        try:
            with sync_playwright() as pw:
                browser = pw.chromium.launch(channel=None if channel == "chromium" else channel)
                try:
                    for mode in spec.get("views", ["desktop"]):
                        raw, active, events = run_flow(browser, spec, mode, temp)
                        clips.append(encode(ff, raw, temp/(mode+".mp4"), mode, active, events,
                                            spec.get("trimIdle", True)))
                finally:
                    browser.close()
        except Error:
            raise ValueError("Browser capture failed. Check installed browser, Playwright FFmpeg, "
                             "app availability and the exact ready text.") from None
        out.mkdir()
        for clip in clips:
            (temp/clip["clip"]).rename(out/clip["clip"])
        for name, data in [("scene.json", scene(clips)), ("timings.json", clips)]:
            (out/name).write_text(json.dumps(data, indent=2)+"\n", encoding="utf-8")
    return clips


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workflow", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--browser", choices=["msedge", "chrome", "chromium"], default="msedge")
    parser.add_argument("--check", action="store_true", help="Validate without opening the app")
    args = parser.parse_args()
    try:
        spec = json.loads(args.workflow.read_text(encoding="utf-8-sig"))
        if args.check:
            validate(spec)
            if args.out.exists():
                raise ValueError("Choose a new output directory")
            print("Valid workflow. No browser actions performed.")
        else:
            print(json.dumps(record(spec, args.out.resolve(), args.browser), indent=2))
    except (ValueError, TypeError, OSError, RuntimeError, subprocess.SubprocessError) as exc:
        print(str(exc), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
