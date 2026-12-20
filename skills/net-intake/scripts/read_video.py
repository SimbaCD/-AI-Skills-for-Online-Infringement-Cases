"""Inspect a recording, extract requested frames, or prepare a visual overview."""
import argparse
from bisect import bisect_left
from fractions import Fraction
import json
import math
import os
from pathlib import Path
import re
import subprocess
import tempfile


def run(command):
    return subprocess.run(command, check=True, capture_output=True)


def inspect(source):
    result = run(["ffprobe", "-v", "error", "-show_format", "-show_streams",
                  "-of", "json", str(source)])
    info = json.loads(result.stdout)
    streams = info["streams"]
    video = next((s for s in streams if s["codec_type"] == "video"
                  and not s.get("disposition", {}).get("attached_pic")), None)
    if video is None:
        raise ValueError("No video track")
    return {"source": str(source), "container": info["format"].get("format_name"),
            "duration": info["format"].get("duration"), "video_stream": video["index"],
            "codec": video["codec_name"], "width": video["width"], "height": video["height"],
            "audio_streams": [s["index"] for s in streams if s["codec_type"] == "audio"]}


def overview_samples(source, meta):
    duration = float(meta["duration"] or 0)
    if not math.isfinite(duration) or duration <= 0:
        raise ValueError("Overview requires a known duration. Use --at to request frames.")
    bins = min(12, max(1, math.ceil(duration)))
    samples = {round(i * duration / bins, 6): "interval" for i in range(bins)}
    # Keep the two largest detected changes per time band so scrolling in one
    # passage cannot fill the whole overview. Retain both ends of a short insert.
    changes = [[] for _ in range(bins)]
    filt = ("setpts=PTS-STARTPTS,scale=192:-2,select='gt(scene,0.015)',"
            "metadata=print:key=lavfi.scene_score:file=-")
    result = run(["ffmpeg", "-nostdin", "-v", "error", "-i", str(source),
                  "-map", f"0:{meta['video_stream']}", "-vf", filt,
                  "-an", "-f", "null", "-"])
    for second, score in re.findall(rb"pts_time:([\d.eE+-]+)\s+lavfi.scene_score=([\d.]+)",
                                    result.stdout):
        t = float(second)
        if 0 <= t < duration:
            group = changes[min(bins - 1, int(t * bins / duration))]
            group.append((float(score), t))
            group.sort(reverse=True)
            del group[2:]
    for group in changes:
        for _, t in group:
            samples[t] = "visual change"
    return sorted(samples.items())


def audio_peaks(source, meta):
    peaks = []
    for stream in meta["audio_streams"]:
        result = run(["ffmpeg", "-nostdin", "-hide_banner", "-nostats", "-i", str(source),
                      "-map", f"0:{stream}", "-af",
                      "astats=measure_perchannel=none:measure_overall=Peak_level",
                      "-f", "null", "-"])
        match = re.search(rb"Peak level dB:\s*(-inf|[-\d.]+)", result.stderr)
        peaks.append({"stream": stream, "peak_dbfs": match[1].decode() if match else None})
    return peaks


def make_sheet(frames, directory):
    from PIL import Image, ImageDraw
    cols = min(4, len(frames))
    sheet = Image.new("RGB", (cols * 244, math.ceil(len(frames) / cols) * 260), "white")
    draw = ImageDraw.Draw(sheet)
    for i, frame in enumerate(frames):
        x, y = (i % cols) * 244, (i // cols) * 260
        with Image.open(directory / frame["file"]) as picture:
            picture.thumbnail((238, 232))
            sheet.paste(picture, (x + (244 - picture.width) // 2, y))
        draw.text((x + 5, y + 234), f"{frame['seek_seconds']:.3f} s  {frame['reason']}", fill="black")
    sheet.save(directory / "overview.jpg", quality=90)


def review_frames(source, meta, window, directory):
    """Export each displayed frame overlapping [start, end), including a held frame."""
    start, end = map(Fraction, window)
    if not 0 <= start < end:
        raise ValueError("Review requires 0 <= start < end (seconds)")
    stream = str(meta["video_stream"])
    probe = run(["ffprobe", "-v", "error", "-select_streams", stream, "-show_frames",
                 "-show_entries", "frame=best_effort_timestamp,duration,pkt_duration:stream=time_base",
                 "-of", "json", str(source)])
    detail = json.loads(probe.stdout)
    tb = Fraction(detail["streams"][0]["time_base"])
    records = detail.get("frames", [])
    if not records or any("best_effort_timestamp" not in frame for frame in records):
        raise ValueError("Cannot establish a timestamp for every source frame")
    pts = [int(frame["best_effort_timestamp"]) for frame in records]
    if any(b < a for a, b in zip(pts, pts[1:])):
        raise ValueError("Source presentation timestamps are out of order")
    lo = pts[0] + start / tb
    hi = pts[0] + end / tb
    last_duration = records[-1].get("duration") or records[-1].get("pkt_duration")
    if lo > pts[-1] and (not last_duration or lo >= pts[-1] + int(last_duration)):
        raise ValueError("Review begins beyond the video frames")
    first = bisect_left(pts, lo)
    if first and (first == len(pts) or pts[first] != lo):
        first -= 1
    stop = bisect_left(pts, hi)
    count = stop - first
    run(["ffmpeg", "-nostdin", "-v", "error", "-xerror", "-i", str(source),
         "-map", "0:" + stream, "-vf", f"select='between(n,{first},{stop - 1})'",
         "-frames:v", str(count), "-fps_mode", "passthrough",
         str(directory / "frame-%06d.png")])
    frames = []
    for i in range(first, stop):
        name = f"frame-{i - first + 1:06d}.png"
        if not (directory / name).is_file():
            raise ValueError(f"Missing decoded image for source frame {i}")
        frames.append({"file": name, "source_index": i, "pts": pts[i],
                       "seconds": float((pts[i] - pts[0]) * tb)})
    index = {"start_seconds": float(start), "end_seconds": float(end),
             "time_base": str(tb), "origin_pts": pts[0], "frames": frames}
    (directory / "review.json").write_text(json.dumps(index, indent=2), encoding="utf-8")
    return count


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("video", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--at", nargs="+", type=float, help="requested seconds from start")
    mode.add_argument("--overview", action="store_true", help="sample the timeline and scene changes")
    mode.add_argument("--review", nargs=2, metavar=("START", "END"),
                      help="export every source frame displayed in this window, in seconds")
    parser.add_argument("--out", type=Path, help="new directory for preview images")
    args = parser.parse_args()
    if bool(args.at or args.overview or args.review) != bool(args.out):
        parser.error("Provide a new --out directory with --at, --overview or --review")
    source = args.video.resolve(strict=True)
    meta = inspect(source)
    if args.out:
        target = args.out.resolve()
        if target.exists():
            raise FileExistsError(f"Output already exists: {target}")
        target.parent.mkdir(parents=True, exist_ok=True)
        samples = overview_samples(source, meta) if args.overview else [(t, "requested") for t in (args.at or [])]
        with tempfile.TemporaryDirectory(dir=target.parent) as tmp:
            directory = Path(tmp) / "frames"
            directory.mkdir()
            if args.review:
                meta["review_frame_count"] = review_frames(source, meta, args.review, directory)
            frames = []
            for i, (t, reason) in enumerate(samples, 1):
                if not math.isfinite(t) or t < 0 or (meta["duration"] and t >= float(meta["duration"])):
                    raise ValueError("Sample time outside video duration")
                name = f"{i:03d}-seek-{t:.3f}.png"
                run(["ffmpeg", "-nostdin", "-v", "error", "-n", "-ss", str(t),
                     "-i", str(source), "-map", f"0:{meta['video_stream']}",
                     "-frames:v", "1", str(directory / name)])
                if not (directory / name).is_file():
                    if args.overview:
                        continue
                    raise ValueError(f"No frame at requested offset {t}")
                frames.append({"file": name, "seek_seconds": t, "reason": reason})
            if args.overview:
                if not frames:
                    raise ValueError("No decodable overview frames")
                make_sheet(frames, directory)
                meta.update(frames=frames, audio_peaks=audio_peaks(source, meta))
                (directory / "overview.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
            os.rename(directory, target)
    print(json.dumps(meta, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except subprocess.CalledProcessError as exc:
        raise SystemExit(exc.stderr.decode(errors="replace").strip() or str(exc))
    except (ValueError, OSError, ImportError) as exc:
        raise SystemExit(str(exc))
