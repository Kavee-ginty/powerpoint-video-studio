"""Exercise real browser recording against a disposable loopback app."""
import argparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import importlib.util
import json
from pathlib import Path
import subprocess
import sys
from threading import Thread

import imageio_ffmpeg as ff

HTML = """<!doctype html><meta name="viewport" content="width=device-width, initial-scale=1">
<style>
body{margin:0;background:#eff3f1;color:#143b38;font:18px 'Segoe UI',sans-serif}
header{background:#113732;color:white;padding:24px 6%;font-size:24px;font-weight:700}
main{max-width:600px;width:88%;margin:6vh auto}
article{background:white;border-radius:20px;padding:26px}
h1{font-size:32px}input,select,button{display:block;width:100%;box-sizing:border-box;
padding:12px;border-radius:10px;border:1px solid #adc6bb;font-size:18px;margin:8px 0 20px}
button{background:#c1f56d;border:none;font-weight:bold;color:#113732}
#done{background:#167256;color:white}#more{margin-top:120vh}
</style>
<header>Dispatch &nbsp; / &nbsp; Demo</header>
<main><h1>Outgoing orders</h1><article id="order">
<label>Pickup lane<input autocomplete="off" id="lane"></label>
<label>Service<select id="service"><option>Regular</option><option>Express</option></select></label>
<button onclick="assign()">Assign pickup</button></article>
<article hidden id="done"><h2>Pickup assigned</h2><p id="summary"></p></article>
<div id="more">More options</div><label>Private field<input type=password></label>
<a href="/next">Next page</a><a href="/next" target="_blank">Popup</a>
<a href="http://localhost:1/other">Outside</a></main>
<script>
function assign(){
 if(document.getElementById('lane').value!=='Lane 3'||document.getElementById('service').value!=='Express')return;
 document.querySelector('button').textContent='Assigning pickup';
 setTimeout(()=>{
 document.getElementById('summary').textContent='Express pickup at Lane 3';
 document.getElementById('order').hidden=true;
 document.getElementById('done').hidden=false;
 },3400)
}
</script>"""


class App(BaseHTTPRequestHandler):
    def do_GET(self):
        body = (HTML if self.path == '/' else '<h1>Second screen</h1>').encode()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *args):
        pass


def check_video(file, size):
    frames = ff.read_frames(str(file), pix_fmt="rgb24")
    data = next(frames)
    assert data["size"] == size and data["codec"] == "h264", data
    first = next(frames)
    # No synchronization slate should leak into the output.
    def check_frame(frame):
        assert not (frame[2] > 220 and
                    ((frame[0] > 220 and frame[1] < 45) or (frame[0] < 45 and frame[1] > 220)))
    check_frame(first)
    last = first
    n = 1
    for frame in frames:
        check_frame(frame)
        n += 1
        last = frame
    assert n > data["fps"]*3 and first != last
    # Check the interior of the large confirmation panel, clear of its text.
    def green_pixels(frame):
        return sum(1 for r,g,b in zip(frame[::90],frame[1::90],frame[2::90])
                   if r < 55 and 92 < g < 140 and 60 < b < 110)
    assert green_pixels(last) > green_pixels(first)+300, "Confirmation missing from final frame"


def test(rec, out, url, browser):
    def workflow(steps):
        return {"url":url,"ready":"Outgoing orders","steps":steps}
    def click(name):
        return {"action":"click","role":"link","name":name}
    def expect(text):
        return {"action":"expect","text":text}
    spec=workflow([{"action":"type","label":"Pickup lane","value":"Lane 3"},
                   {"action":"select","label":"Service","value":"Express"},
                   {"action":"click","name":"Assign pickup"},expect("Express pickup at Lane 3")])
    spec["views"]=["desktop","phone"]
    out.mkdir(parents=True)
    specfile=out/"workflow.json"
    specfile.write_text(json.dumps(spec),encoding="utf-8-sig")
    target=out/"capture"
    command=[sys.executable,rec.__file__,str(specfile),str(target),"--browser",browser]
    subprocess.run(command+["--check"],check=True)
    assert not target.exists()
    subprocess.run(command,check=True,timeout=150)
    clips=json.loads((target/"timings.json").read_text())
    scene=json.loads((target/"scene.json").read_text())
    assert len(clips)==len(scene["slides"])==2
    for c,slide in zip(clips,scene["slides"]):
        elem=slide["elements"][0]
        assert elem["path"]==c["clip"] and c["duration"]<slide["duration"]
        assert c["idleCuts"] and c["steps"][-1]["end"] < c["duration"]-.6
        assert "Lane 3" not in json.dumps(c)
        check_video(target/c["clip"],rec.SIZES[c["view"]])
    print("PASS desktop and phone, idle cuts, expected result, timing and scene",flush=True)
    for name,steps in [
        ("password",[{"action":"type","label":"Private field","value":"dummy"},expect("Ready")]),
        ("popup",[click("Popup"),expect("Second screen")]),
        ("outside",[click("Outside"),expect("Second screen")]),
        ("wrong-result",[expect("Never shown")])]:
        try:
            rec.record(workflow(steps),out/name,browser)
        except ValueError as exc:
            assert "step 1" in str(exc) and not (out/name).exists(), str(exc)
        else:
            raise AssertionError(name)
        print("PASS rejected",name,flush=True)
    alt=workflow([{"action":"scroll","text":"More options"},click("Next page"),expect("Second screen")])
    alt.update(trimIdle=False,highlight=False)
    rec.record(alt,out/"navigation",browser)
    assert (out/"navigation/desktop.mp4").is_file()
    print("PASS scroll, same-origin navigation, disabled highlights and cuts")


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("out",type=Path)
    parser.add_argument("--skill",type=Path,default=Path(__file__).resolve().parents[1]/"skills/powerpoint-video-studio")
    parser.add_argument("--browser",default="msedge")
    args=parser.parse_args()
    module=importlib.util.spec_from_file_location("recorder",args.skill/"scripts/record_app.py")
    rec=importlib.util.module_from_spec(module)
    module.loader.exec_module(rec)
    with ThreadingHTTPServer(("127.0.0.1",0),App) as server:
        Thread(target=server.serve_forever,daemon=True).start()
        try:
            test(rec,args.out,f"http://127.0.0.1:{server.server_port}/",args.browser)
        finally:
            server.shutdown()
