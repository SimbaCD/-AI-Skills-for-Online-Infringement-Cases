"""Read a public Xiaohongshu share page and save only its own video. No login or platform API."""
import argparse
import json
import re
import subprocess
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

MOBILE = ("Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 "
          "(KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1")


def fetch(url, media=False):
    p = urlsplit(url)
    if p.scheme not in ("http", "https") or not p.hostname or p.username is not None or p.port:
        raise ValueError("链接格式不符")
    if media:
        if not p.hostname.endswith(".xhscdn.com") or not p.path.endswith(".mp4"):
            raise ValueError("非小红书公开 MP4")
    elif p.hostname not in ("xhslink.com", "www.xhslink.com", "xiaohongshu.com", "www.xiaohongshu.com"):
        raise ValueError("仅支持小红书分享链接")
    # Check each redirect separately and never pass through credentials or a curl config.
    url = urlunsplit(("https", p.hostname, p.path, p.query, ""))
    result = subprocess.run(["curl", "-q", "-gsSf", "--compressed", "--proto", "=https",
                             "--max-time", "90" if media else "18", "--connect-timeout", "8",
                             "--max-filesize", str((256 if media else 8) << 20), "-A", MOBILE,
                             "-w", r"\n%{redirect_url}", "--", url], capture_output=True)
    if result.returncode:
        raise ValueError(f"公开访问未成功（curl {result.returncode}）")
    body, _, location = result.stdout.rpartition(b"\n")
    return body, location.decode().strip()


def read_note(url):
    for _ in range(4):
        body, redirect = fetch(url)
        if not redirect:
            break
        url = redirect
    match = re.fullmatch(r"/(?:discovery/item|explore)/([a-f0-9]{24})/?", urlsplit(url).path)
    if redirect or not match:
        raise ValueError("分享页未落到公开笔记")
    page = body.decode("utf-8")
    for field in re.finditer(r'"noteData"\s*:\s*', page):
        try:
            note = json.JSONDecoder().raw_decode(page, field.end())[0]
        except ValueError:
            continue
        if isinstance(note, dict) and note.get("noteId") == match[1]:
            return note
    raise ValueError("未核到本条笔记的公开内容")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("url")
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.output.exists() or args.output.suffix.lower() != ".mp4":
        raise ValueError("请指定新的 MP4 文件名")
    note = read_note(args.url.strip())
    user = note.get("user") or {}
    info = {"笔记编号": note["noteId"], "作者": user.get("nickName") or user.get("nickname"),
            "标题": note.get("title"), "配文": note.get("desc")}
    stamp = str(note.get("time", ""))
    if re.fullmatch(r"\d{13}", stamp):
        info["页面时间（北京时间）"] = datetime.fromtimestamp(
            int(stamp) / 1000, timezone(timedelta(hours=8))).isoformat()
    print(json.dumps(info, ensure_ascii=False), flush=True)
    video = note.get("video") or {}
    media = video.get("media") or {}
    if not media and video.get("mediaV2"):
        media = json.loads(video["mediaV2"])
    stream = media.get("stream") or {}
    for fmt in ("h264", "h265", "av1"):
        for variant in (stream.get(fmt) or [])[:1]:
            src = variant.get("masterUrl") or variant.get("master_url")
            if not src:
                continue
            try:
                body, redirect = fetch(src, media=True)
            except ValueError:
                continue
            if not redirect and body[4:8] == b"ftyp":
                args.output.parent.mkdir(parents=True, exist_ok=True)
                with args.output.open("xb") as out:
                    out.write(body)
                print(f"已读取 {len(body)} 字节。分析前核对时长和画面。")
                return
    raise ValueError("本页未取得可用的公开视频文件")


if __name__ == "__main__":
    try:
        main()
    except (ValueError, OSError, TypeError, AttributeError, KeyError) as exc:
        raise SystemExit(f"{exc}。请用浏览器核对原帖。") from None
