"""Finish a desktop PowerPoint MP4 with a gentle opening and closing."""
import argparse
from pathlib import Path
import re
import shutil
import subprocess
import tempfile


def executable():
    if path := shutil.which("ffmpeg"):
        return path
    try:
        from imageio_ffmpeg import get_ffmpeg_exe
    except ImportError:
        raise SystemExit("Install FFmpeg or imageio-ffmpeg for smooth exports.")
    return get_ffmpeg_exe()


def inspect_video(ff, source):
    info = subprocess.run([ff, "-hide_banner", "-i", str(source)], capture_output=True,
                          encoding="utf-8", errors="replace").stderr
    match = re.search(r"Duration: (\d+):(\d+):(\d+\.\d+)", info)
    if not match or "Video:" not in info:
        raise ValueError("Expected a PowerPoint MP4 with a known duration")
    h, m, s = map(float, match.groups())
    return 3600*h + 60*m + s, "Audio:" in info


def shift_srt(text):
    def later(match):
        h, m, s, ms = map(int, match.groups())
        m, s = divmod(60*m + s + 1, 60)
        return f"{h + m//60:02}:{m%60:02}:{s:02},{ms:03}"
    stamp = r"(\d+):(\d\d):(\d\d),(\d{3})"
    return "\n".join(re.sub(stamp, later, line, count=2) if " --> " in line else line
                     for line in text.splitlines()) + "\n"


def finish(source, output, music=None, captions=None, color="101D3B", music_db=-18):
    if output.suffix.lower() != ".mp4" or not re.fullmatch("[0-9a-fA-F]{6}", color):
        raise ValueError("Use an MP4 output and a six-digit hex colour")
    sidecar = output.with_suffix(".srt")
    if output.exists() or (captions and sidecar.exists()):
        raise FileExistsError("Choose a fresh output name")
    if captions:
        shifted = shift_srt(captions.read_text(encoding="utf-8-sig"))
    ff = executable()
    length, audio = inspect_video(ff, source.resolve())
    # One second before the first word, then 0.85 s to read and 1.65 s to fade.
    end = length + 3.5
    cmd = [ff, "-nostdin", "-v", "error", "-n", "-i", str(source.resolve())]
    filters = [f"[0:v:0]fps=30,tpad=start_mode=clone:start=30:stop_mode=clone:stop_duration=3,"
               f"fade=in:st=0:d=1:color=0x{color},fade=out:st={end-1.65}:d=1.65:color=0x{color}[v]"]
    tracks = []
    if audio:
        filters.append("[0:a:0]aresample=48000,adelay=1000:all=1,apad[original]")
        tracks.append("[original]")
    if music:
        cmd += ["-i", str(music.resolve())]
        filters.append(f"[1:a:0]aresample=48000,volume={music_db}dB,"
                       f"afade=in:d=1:curve=hsin,afade=out:st={end-2.5}:d=2.5:curve=hsin,apad[bed]")
        tracks.insert(0, "[bed]")
    if tracks:
        filters.append("".join(tracks) + f"amix=inputs={len(tracks)}:normalize=0,"
                       "alimiter=limit=0.83:level=false:latency=true[a]")
    cmd += ["-filter_complex", ";".join(filters), "-map", "[v]"]
    if tracks:
        cmd += ["-map", "[a]", "-c:a", "aac", "-b:a", "256k"]
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output.parent) as temp:
        candidate = Path(temp) / "finished.mp4"
        subprocess.run(cmd + ["-t", str(end), "-c:v", "libx264", "-crf", "16",
                              "-pix_fmt", "yuv420p", "-movflags", "+faststart",
                              str(candidate)], check=True)
        with candidate.open("rb") as src, output.open("xb") as dest:
            shutil.copyfileobj(src, dest)
    if captions:
        with sidecar.open("x", encoding="utf-8-sig") as out:
            out.write(shifted)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--music", type=Path, help="Continuous bed for silent or voice-only video")
    parser.add_argument("--music-db", type=float, default=-18, help="Music gain in dB")
    parser.add_argument("--captions", type=Path, help="Original SRT to shift with narration")
    parser.add_argument("--color", default="101D3B", help="Six-digit fade colour")
    try:
        finish(**vars(parser.parse_args()))
    except (OSError, ValueError, subprocess.CalledProcessError) as error:
        parser.error(str(error))
