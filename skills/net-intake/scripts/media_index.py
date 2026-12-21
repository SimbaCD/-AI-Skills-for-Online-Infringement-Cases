"""Local OCR and speech indexing. Output is a draft for checking against the source."""
import argparse
import json
import math
import subprocess
import sys
import tempfile
import wave
from pathlib import Path


def recognize_frame(path, engine):
    result = engine(str(path))
    if result.txts is None:
        return []
    return [{"text": text, "score": float(score), "box_pixels": box.tolist()}
            for text, score, box in zip(result.txts, result.scores, result.boxes)]


def read_pdf(path, force_ocr):
    import pypdfium2 as pdfium
    from pypdfium2 import raw
    from contextlib import closing

    pages = []
    engine = None
    unavailable = None
    # Check for graphics even if the page already has a selectable text layer.
    graphical = [raw.FPDF_PAGEOBJ_IMAGE, raw.FPDF_PAGEOBJ_PATH,
                 raw.FPDF_PAGEOBJ_SHADING, raw.FPDF_PAGEOBJ_FORM]
    try:
        with closing(pdfium.PdfDocument(path)) as document, tempfile.TemporaryDirectory() as directory:
            for i in range(len(document)):
                page = document[i]
                try:
                    textpage = page.get_textpage()
                    try:
                        text = textpage.get_text_bounded().strip()
                    finally:
                        textpage.close()
                    record = {"page": i + 1, "embedded_text": text}
                    if force_ocr or not text or any(page.get_objects(filter=graphical)):
                        if engine is None and not unavailable:
                            try:
                                from rapidocr import RapidOCR
                                engine = RapidOCR()
                            except (ImportError, OSError, RuntimeError, ValueError) as exc:
                                unavailable = "OCR 初始化失败：" + type(exc).__name__
                        if unavailable:
                            record["ocr_issue"] = unavailable
                        else:
                            try:
                                image = Path(directory) / "page.png"
                                bitmap = page.render(scale=200 / 72)
                                try:
                                    with bitmap.to_pil() as rendered:
                                        rendered.save(image)
                                finally:
                                    bitmap.close()
                                record.update(render_dpi=200, lines=recognize_frame(image, engine))
                                if not record["lines"]:
                                    record["ocr_issue"] = "未识别到图中文字，须核对原页"
                            except (ImportError, OSError, RuntimeError, ValueError, pdfium.PdfiumError) as exc:
                                record["ocr_issue"] = "本页识别失败：" + type(exc).__name__
                    pages.append(record)
                finally:
                    page.close()
    except pdfium.PdfiumError as exc:
        raise ValueError("PDF 无法读取，请检查文件或使用已获授权的可读副本") from exc
    return pages


def transcribe(args, path):
    import whisper

    model = Path(args.model).expanduser().resolve(strict=True)
    with tempfile.TemporaryDirectory() as directory:
        audio = Path(directory) / "clip.wav"
        command = ["ffmpeg", "-nostdin", "-v", "error", "-i", str(path), "-ss", str(args.start)]
        if args.duration is not None:
            command.extend(["-t", str(args.duration)])
        command.extend(["-map", f"0:a:{args.track}", "-ac", "1", "-ar", "16000",
                        "-c:a", "pcm_s16le", str(audio)])
        subprocess.run(command, check=True)
        with wave.open(str(audio), "rb") as wav:
            length = wav.getnframes() / wav.getframerate()
            if length and not any(any(block) for block in iter(lambda: wav.readframes(16000), b"")):
                return [], "digital_silence"
        if length <= 0:
            raise ValueError("No audio samples in requested time window")
        options = {}
        if args.review:
            # Use the waveform again, without feeding the disputed quote to the decoder.
            options.update(temperature=0, beam_size=5, condition_on_previous_text=False)
            if args.language == "zh":
                options["initial_prompt"] = "以下是普通话录音的简体中文逐字稿。"
            if args.terms:
                options["initial_prompt"] = (options.get("initial_prompt", "") + " " + args.terms).strip()
        result = whisper.load_model(str(model), device="cpu").transcribe(
            str(audio), language=args.language, fp16=False, verbose=None, **options)
    return [{"start_seconds": round(args.start + segment["start"], 3),
             "end_seconds": round(args.start + min(segment["end"], length), 3),
             "text": segment["text"].strip()} for segment in result["segments"]
            if segment["start"] < min(segment["end"], length)], "decoded"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    tasks = parser.add_subparsers(dest="task", required=True)
    ocr = tasks.add_parser("ocr")
    pdf = tasks.add_parser("pdf")
    pdf.add_argument("--force-ocr", action="store_true", help="render every page, including text-only pages")
    speech = tasks.add_parser("speech")
    for task in (ocr, pdf, speech):
        task.add_argument("source", type=Path)
        task.add_argument("output", type=Path, help="new JSON file")
    speech.add_argument("--model", required=True, help="local multilingual Whisper .pt file")
    speech.add_argument("--language", default="zh")
    speech.add_argument("--track", type=int, default=0, help="zero-based audio track")
    speech.add_argument("--start", type=float, default=0)
    speech.add_argument("--duration", type=float)
    speech.add_argument("--review", action="store_true",
                        help="Re-decode a disputed window from audio; write a separate candidate")
    speech.add_argument("--terms", help="Optional independently sourced vocabulary; biases decoding")
    args = parser.parse_args()
    path = args.source.resolve(strict=True)
    if args.output.exists():
        parser.error("Choose a new output filename")
    data = {"source": str(path), "method": args.task, "review_status": "unverified"}
    if args.task == "ocr":
        from rapidocr import RapidOCR

        data["lines"] = recognize_frame(path, RapidOCR())
    elif args.task == "pdf":
        data["pages"] = read_pdf(path, args.force_ocr)
        pending = [p for p in data["pages"] if "ocr_issue" in p]
        if pending:
            data["review_status"] = "partial"
            data["check_images"] = [p["page"] for p in pending if p["embedded_text"]]
            data["no_text"] = [p["page"] for p in pending if not p["embedded_text"]]
            print("读取不完整。已保留文字，须回看图形或重试 OCR 的页码：",
                  data["check_images"], "未取得文字的页码：", data["no_text"], file=sys.stderr)
    else:
        if args.terms and not args.review:
            parser.error("--terms is only for a separately recorded review pass")
        if (args.track < 0 or not math.isfinite(args.start) or args.start < 0 or
                (args.duration is not None and (not math.isfinite(args.duration) or args.duration <= 0))):
            parser.error("Invalid track or time window")
        segments, audio_status = transcribe(args, path)
        data.update(audio_status=audio_status, audio_track=args.track, model=Path(args.model).name,
                    decode_pass="review_candidate" if args.review else "first_pass",
                    vocabulary_hint=args.terms,
                    language=args.language, offset_seconds=args.start,
                    segments=segments)
    with args.output.open("x", encoding="utf-8") as out:
        json.dump(data, out, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, subprocess.CalledProcessError) as error:
        raise SystemExit(f"Media indexing failed: {error}") from None
