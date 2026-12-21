"""按定稿 Word 目录构建静态 PDF 证据册，定向回填页码并检查一致性。"""
from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import re
import tempfile
import zipfile
from pathlib import Path

from lxml import etree as E
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter, Transformation
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W = "{" + NS["w"] + "}"
XML = "word/document.xml"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def digest(path):
    with Path(path).open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def load(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def save(path, obj):
    Path(path).write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def norm(value):
    return re.sub(r"\s+", "", str(value))


def cell_text(cell):
    return "".join(cell.xpath(".//w:t/text()", namespaces=NS))


def resolve(base, value):
    p = Path(value)
    return (p if p.is_absolute() else base / p).resolve()


def checked_file(base, spec):
    p = resolve(base, spec["path"])
    require(p.is_file(), f"文件不存在：{p}")
    require(digest(p) == spec["sha256"], f"文件版本已变化，请重新核对目录或原件：{p}")
    return p


def read_catalog(path, spec, entries):
    with zipfile.ZipFile(path) as z:
        root = E.fromstring(z.read(XML), E.XMLParser(resolve_entities=False, no_network=True))
    require(not root.xpath(".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo", namespaces=NS),
            "目录含未处理的修订；请取得用户定稿版本，不要自动接受修订。")
    tables = root.xpath("./w:body/w:tbl", namespaces=NS)
    ti = spec.get("table", 1) - 1
    require(0 <= ti < len(tables), "目录表格位置不存在。")
    cols = [spec.get(k, d) - 1 for k, d in
            [("number_column", 1), ("name_column", 2), ("page_column", 5)]]
    require(min(cols) >= 0 and len(set(cols)) == 3, "编号、名称、页码列配置无效。")
    rows = []
    for row_index, tr in enumerate(tables[ti].findall(W + "tr"), 1):
        before = tr.find("./" + W + "trPr/" + W + "gridBefore")
        logical = [None] * (int(before.get(W + "val")) if before is not None else 0)
        for tc in tr.findall(W + "tc"):
            span = tc.find("./" + W + "tcPr/" + W + "gridSpan")
            logical.extend([tc] * (int(span.get(W + "val")) if span is not None else 1))
        require(len(logical) > max(cols), f"目录第 {row_index} 行列数不足。")
        cells = [logical[i] for i in cols]
        require(all(c is not None for c in cells), "指定列位于缺省表格单元格中。")
        if len({id(c) for c in cells}) < 3:
            continue  # 跨列的组证明对象行。
        number, name = (norm(cell_text(c)) for c in cells[:2])
        if number in {"序号", "编号", "证据编号"}:
            continue
        if not number and not name:
            continue
        require(number and name, f"目录第 {row_index} 行缺少编号或名称。")
        require(not any(c.xpath("./w:tcPr/w:vMerge", namespaces=NS) for c in cells),
                f"目录第 {row_index} 行编号、名称或页码纵向合并，请使用定向文档编辑。")
        rows.append((number, name, cells[2]))
    require(len(rows) == len(entries), "目录条目数量与编排清单不一致，可能漏项或残留模板行。")
    require(len({r[0] for r in rows}) == len(rows), "目录存在重复证据编号。")
    for row, item in zip(rows, entries):
        require(row[:2] == (norm(item["number"]), norm(item["title"])),
                f"目录顺序、编号或名称不匹配：{item['number']} {item['title']}")
    return root, [r[2] for r in rows]


def image_pdf(path):
    with Image.open(path) as original:
        require(getattr(original, "n_frames", 1) == 1, "多帧图片请先转换成经检查的 PDF。")
        im = ImageOps.exif_transpose(original).convert("RGBA")
        white = Image.new("RGBA", im.size, "white")
        white.alpha_composite(im)
        im = white.convert("RGB")
        width, height = (842, 595) if im.width > im.height else (595, 842)
        ratio = min(width / im.width, height / im.height)
        w, h = im.width * ratio, im.height * ratio
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=(width, height))
        c.drawImage(ImageReader(im), (width - w) / 2, (height - h) / 2, w, h)
        c.save()
    return PdfReader(io.BytesIO(buf.getvalue()))


IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"}
A4 = (595.276, 841.89)


def open_source(path):
    if path.suffix.lower() == ".pdf":
        reader = PdfReader(path)
        require(not reader.is_encrypted, f"加密 PDF 请先提供可读取的副本：{path}")
        return reader
    require(path.suffix.lower() in IMAGE_SUFFIXES,
            f"此工具只接收 PDF 与单帧 PNG、JPEG、BMP、TIFF；请先转换并检查：{path}")
    return image_pdf(path)


def append_page(writer, source_page, number):
    owner = PdfWriter()
    page = owner.add_page(source_page)
    require(not page.get("/Annots"), "原页含批注、表单或链接注释；请先生成并核对静态 PDF 副本。")
    require(float(page.get("/UserUnit", 1)) == 1, "特殊 PDF 页面单位需先规范化并检查。")
    if page.rotation:
        page.transfer_rotation_to_content()
    box = page.cropbox
    left, bottom = float(box.left), float(box.bottom)
    width, height = float(box.width), float(box.height)
    require(width > 0 and height > 0, "原页尺寸无效。")
    page_w, page_h = A4
    footer, margin = 36, 18
    available = page_h - footer - margin
    scale = min((page_w - 2 * margin) / width, available / height)
    x0 = (page_w - width * scale) / 2
    y0 = footer + (available - height * scale) / 2
    t = Transformation().translate(-left, -bottom).scale(scale, scale).translate(x0, y0)
    output = writer.add_blank_page(page_w, page_h)
    output.merge_transformed_page(page, t)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))
    c.setFont("Helvetica", 10)
    c.drawCentredString(page_w / 2, (footer - 10) / 2 + 2, str(number))
    c.save()
    output.merge_page(PdfReader(io.BytesIO(buf.getvalue())).pages[0])


def build(manifest_path, output_dir):
    manifest_path = Path(manifest_path).resolve()
    base = manifest_path.parent
    m = load(manifest_path)
    require(m.get("schema_version") == 1, "不支持的清单版本。")
    approval = m.get("approval", {})
    require(approval.get("status") == "用户已定稿" and str(approval.get("instruction", "")).strip(),
            "尚无用户定稿依据，停止成册。")
    entries = m["entries"]
    require(entries and len({e["id"] for e in entries}) == len(entries), "条目为空或稳定标识重复。")
    catalog = checked_file(base, m["catalog"])
    read_catalog(catalog, m["catalog"], entries)
    pg = m.get("pagination", {})
    require(isinstance(pg, dict) and pg in ({}, {"page_mode": "a4"}),
            "仅支持从第 1 页起连续编号的 A4 版式，请复核编排要求。")
    start = 1
    destination = Path(output_dir).resolve()
    require(not destination.exists(), "输出目录已存在；请使用新的输出目录，保留既有版本。")
    destination.parent.mkdir(parents=True, exist_ok=True)
    writer = PdfWriter()
    page_map, sources, used_pages = [], {}, set()
    for item in entries:
        if item.get("external"):
            require(not item.get("page_text") or item["page_text"] == "/", "另行提交的音视频页码填 /。")
            require(not item.get("sources"), f"证据 {item['number']} 标记为另行提交，不应再映射原件页面。")
            page_map.append({"id": item["id"], "number": item["number"], "title": item["title"],
                             "external": True, "page_text": "/", "source_pages": []})
            continue
        require(item.get("sources"), f"证据 {item['number']} 缺少原件映射。")
        begin = len(writer.pages) + 1
        source_pages = []
        for source in item["sources"]:
            require(not (set(source) - {"path", "sha256", "pages"}), "原件只需填写 path、sha256 和 pages。")
            path = checked_file(base, source)
            sources[str(path)] = source["sha256"]
            reader = open_source(path)
            pages = source["pages"]
            require(isinstance(pages, list) and pages, "选取页码须为非空整数列表，不默认取全文。")
            for n in pages:
                require(type(n) is int and 1 <= n <= len(reader.pages), f"原件页码越界：{path} 第 {n} 页")
                key = (source["sha256"], n)
                require(key not in used_pages, f"原页重复装入：{path} 第 {n} 页")
                used_pages.add(key)
                append_page(writer, reader.pages[n - 1], start + len(writer.pages))
                source_pages.append({"path": str(path), "source_page": n, "pdf_page": len(writer.pages)})
        end = len(writer.pages)
        writer.add_outline_item(f"{item['number']} {item['title']}", begin - 1)
        page_map.append({"id": item["id"], "number": item["number"], "title": item["title"],
                         "pdf_start": begin, "pdf_end": end, "label_start": start + begin - 1,
                         "label_end": start + end - 1, "source_pages": source_pages})
    require(len(writer.pages) > 0, "未提供可编册的书面证据。")
    writer.set_page_label(0, len(writer.pages) - 1, style="/D", start=start)
    # 全部预检与构建成功后才写入临时目录，最终整体发布。
    with tempfile.TemporaryDirectory(prefix=".evidence-build-", dir=destination.parent) as tmp:
        staging = Path(tmp) / "result"
        staging.mkdir()
        pdf = staging / "证据册.pdf"
        writer.write(pdf)
        writer.close()
        result = {"schema_version": 1, "manifest_sha256": digest(manifest_path),
                  "catalog": dict(m["catalog"], path=str(catalog)), "approval": approval,
                  "bundle": {"path": str(destination / pdf.name), "sha256": digest(pdf)},
                  "page_count": len(PdfReader(pdf).pages), "start": start,
                  "layout": {"page_mode": "a4"}, "range_separator": "—",
                  "sources": sources, "entries": page_map}
        save(staging / "页码映射.json", result)
        # 捕获构建期间的原件/目录变动。
        require(digest(catalog) == m["catalog"]["sha256"], "构建期间目录发生变化。")
        for path, sha in sources.items():
            require(digest(path) == sha, f"构建期间原件发生变化：{path}")
        staging.rename(destination)
    validate(destination / "页码映射.json")
    return destination


def validate(map_path, filled_catalog=None):
    map_path = Path(map_path).resolve()
    m = load(map_path)
    sources = m.get("sources")
    used = {page["path"] for entry in m["entries"] for page in entry["source_pages"]}
    require(isinstance(sources, dict) and used and set(sources) == used,
            "原件记录与逐页来源不一致，请重新核实编排清单。")
    for path, sha in sources.items():
        checked_file(map_path.parent, {"path": path, "sha256": sha})
    pdf = checked_file(map_path.parent, m["bundle"])
    reader = PdfReader(pdf)
    require(len(reader.pages) == m["page_count"], "PDF 总页数与映射不一致。")
    require(reader.page_labels == [str(i) for i in range(m["start"], m["start"] + len(reader.pages))],
            "PDF 页标签与映射不一致。")
    sep = m.get("range_separator", "-")   # 旧版映射未记录分隔符时沿用原来的半角连字符
    next_page = 1
    for entry in m["entries"]:
        if entry.get("external"):
            require(not entry["source_pages"], "另行提交的证据不应映射证据册页面。")
            continue
        require(entry["pdf_start"] == next_page and entry["pdf_end"] >= next_page, "证据边界存在遗漏或重叠。")
        require(entry["label_start"] == m["start"] + next_page - 1 and
                entry["label_end"] == m["start"] + entry["pdf_end"] - 1, "展示页码与 PDF 位置不一致。")
        require([p["pdf_page"] for p in entry["source_pages"]] ==
                list(range(entry["pdf_start"], entry["pdf_end"] + 1)), "逐页来源映射不完整。")
        next_page = entry["pdf_end"] + 1
    require(next_page == len(reader.pages) + 1, "PDF 含目录未映射的页面。")
    catalog = checked_file(map_path.parent, m["catalog"])
    root, cells = read_catalog(catalog, m["catalog"], m["entries"])
    if filled_catalog:
        filled_root, filled_cells = read_catalog(filled_catalog, m["catalog"], m["entries"])
        for entry, cell in zip(m["entries"], filled_cells):
            require(cell_text(cell) == page_range(entry, sep), f"回填页码不符：{entry['number']}")
        for cell in cells + filled_cells:
            blank_page_cell(cell)
        require(E.tostring(root, method="c14n") == E.tostring(filled_root, method="c14n"),
                "回填后的目录存在页码之外的正文或格式变化。")
        with zipfile.ZipFile(catalog) as a, zipfile.ZipFile(filled_catalog) as b:
            require(set(a.namelist()) == set(b.namelist()), "回填后的 Word 包文件集合发生变化。")
            require(all(a.read(n) == b.read(n) for n in a.namelist() if n != XML),
                    "页码之外的 Word 组件发生变化。")
    return {"status": "结构校验通过", "pages": len(reader.pages), "entries": len(m["entries"]),
            "visual_review": "需另行渲染检查"}


def page_range(entry, sep="-"):
    if entry.get("external"):
        return entry.get("page_text", "/")
    a, b = entry["label_start"], entry["label_end"]
    return str(a) if a == b else f"{a}{sep}{b}"


def blank_page_cell(cell):
    for node in list(cell):
        if node.tag != W + "tcPr":
            cell.remove(node)


def replace_page_text(cell, text):
    require(not cell.xpath(".//w:fldChar | .//w:hyperlink | .//w:commentRangeStart | .//w:drawing | .//w:sdt", namespaces=NS),
            "页码单元格含域、批注或特殊内容，请使用定向文档编辑。")
    ppr = cell.find("./" + W + "p/" + W + "pPr")
    rpr = cell.find("./" + W + "p/" + W + "r/" + W + "rPr")
    ppr = copy.deepcopy(ppr) if ppr is not None else None
    rpr = copy.deepcopy(rpr) if rpr is not None else None
    blank_page_cell(cell)
    p = E.SubElement(cell, W + "p")
    if ppr is not None:
        p.append(ppr)
    r = E.SubElement(p, W + "r")
    if rpr is not None:
        r.append(rpr)
    E.SubElement(r, W + "t").text = text


def backfill(map_path, output_path):
    map_path = Path(map_path).resolve()
    validate(map_path)
    m = load(map_path)
    catalog = checked_file(map_path.parent, m["catalog"])
    destination = Path(output_path).resolve()
    require(not destination.exists(), "回填输出文件已存在；请使用新文件名，保留定稿文件。")
    require(destination.suffix.lower() == ".docx", "回填输出应为 .docx。")
    root, cells = read_catalog(catalog, m["catalog"], m["entries"])
    sep = m.get("range_separator", "-")
    for entry, cell in zip(m["entries"], cells):
        replace_page_text(cell, page_range(entry, sep))
    xml = E.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".evidence-fill-", dir=destination.parent) as tmp:
        staged = Path(tmp) / "filled.docx"
        with zipfile.ZipFile(catalog) as source, zipfile.ZipFile(staged, "w") as target:
            for info in source.infolist():
                target.writestr(info, xml if info.filename == XML else source.read(info.filename))
        validate(map_path, staged)
        require(not destination.exists(), "回填输出文件已存在。")
        staged.rename(destination)
    return destination


def main():
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest="command", required=True)
    b = sub.add_parser("build")
    b.add_argument("manifest")
    b.add_argument("output_dir")
    f = sub.add_parser("backfill")
    f.add_argument("page_map")
    f.add_argument("output_docx")
    v = sub.add_parser("validate")
    v.add_argument("page_map")
    v.add_argument("--catalog")
    h = sub.add_parser("hash")
    h.add_argument("file")
    args = p.parse_args()
    try:
        if args.command == "build":
            result = str(build(args.manifest, args.output_dir))
        elif args.command == "backfill":
            result = str(backfill(args.page_map, args.output_docx))
        elif args.command == "validate":
            result = validate(args.page_map, args.catalog)
        else:
            result = digest(args.file)
        print(json.dumps(result, ensure_ascii=False))
    except (ValueError, KeyError, OSError, zipfile.BadZipFile) as exc:
        p.exit(2, f"未完成：{exc}\n")


if __name__ == "__main__":
    main()
