"""按文书种类分别套用平台诉讼、申请、代理手续及通用所函模板。"""
import argparse
from collections import Counter
from copy import deepcopy
from io import BytesIO
import json
from pathlib import Path
import re
import runpy
import sys
from zipfile import ZipFile

from docx import Document
from docx.text.paragraph import Paragraph

HERE = Path(__file__).resolve().parents[1]
TEMPLATE = HERE / "assets" / "民事起诉状模板.docx"
# 同一套工具共用所函模板及文档属性、法院名称校验。仅读取制件函数，不启动保全业务。
common = runpy.run_path(str(HERE.parent / "net-procedure" / "scripts" / "render_application.py"))
check, line, lines = (common[k] for k in ("check", "line", "lines"))
FIELDS = {"原告", "被告", "第三人", "案由", "诉讼请求", "事实与理由", "法院",
          "审阅稿法院留空", "具状人", "日期", "附件"}


def complaint(data):
    check(not set(data) - FIELDS, "起诉状未识别的字段：" + "、".join(sorted(set(data) - FIELDS)))
    doc = common["load_template"](TEMPLATE)
    # 仅克隆指定段落。保留范本的文字块、段落格式、空行及分节设置。
    samples = {p.text: p for p in doc.paragraphs}
    body = doc._element.body
    for p in doc.paragraphs:
        body.remove(p._p)
    expected = []

    def add(sample="", **values):
        src = samples[sample]
        p = Paragraph(deepcopy(src._p), doc)
        body.insert_element_before(p._p, "w:sectPr")
        for key, val in values.items():
            token = "〔" + key + "〕"
            runs = [r for r in p.runs if token in r.text]
            check(len(runs) == 1, "诉状模板字段异常：" + key)
            runs[0].text = runs[0].text.replace(token, val)
        expected.append(p.text)
        return p

    add("民事起诉状")
    for role in ("原告", "被告", "第三人"):
        if role == "第三人" and role not in data:
            continue
        parties = data.get(role)
        if isinstance(parties, dict):
            parties = [parties]
        check(isinstance(parties, list) and parties, "请填写" + role)
        for item in parties:
            check(isinstance(item, dict) and set(item) <= {"名称", "信息"}, role + "用名称及分行信息填写")
            name = line(item.get("名称"), role)
            check(not re.match(r"^(原告|被告|第三人)[：:]", name), "名称不重复写诉讼地位")
            if role == "原告":
                add("原告：〔原告〕", 原告=name)
            elif role == "被告":
                add("被告：〔被告〕", 被告=name)
            else:
                party = add("原告：〔原告〕", 原告=name)
                party.runs[0].text = "第三人："
                expected[-1] = "第三人：" + name
            for info in lines(item, "信息", required=False):
                add("〔被告信息〕" if role == "被告" else "〔原告信息〕",
                    **{"被告信息" if role == "被告" else "原告信息": info})
            add()
    cause = line(data.get("案由"), "案由")
    check(not cause.startswith(("案由：", "案由:")), "案由只填名称")
    add("案由：〔案由〕", 案由=cause)
    add()
    add("诉讼请求：")
    for n, value in enumerate(lines(data, "诉讼请求"), 1):
        check(not common["NUM"].match(value), "程序按原版式编号，诉请正文不要预加序号")
        add("〔诉讼请求〕", 诉讼请求=f"{n}.{value}")
    add()
    add("事实与理由：")
    for value in lines(data, "事实与理由"):
        # 只对正文防止跨页孤行。标题、此致和签署区均不设置与下段同页。
        paragraph = add("〔事实与理由〕", 事实与理由=value)
        paragraph.paragraph_format.widow_control = True
    add("此致")
    add("〔法院〕", 法院=common["court_name"](data))
    add()
    add()
    for name in lines(data, "具状人"):
        check(not name.startswith(("具状人：", "具状人:")), "具状人只填署名")
        add("具状人：〔具状人〕", 具状人=name)
    add("〔日期〕", 日期=line(data["日期"], "日期") if "日期" in data else "    年    月    日")
    for item in lines(data, "附件", required=False):
        add("〔原告信息〕", 原告信息=item)
    check(not doc._element.xpath(".//w:pPr/w:keepNext|.//w:pPr/w:keepLines|.//w:pPr/w:pageBreakBefore|"
                                 ".//w:pPr/w:numPr|.//w:pPr/w:outlineLvl|.//w:pPr/w:pStyle|.//w:pPr/w:pBdr"),
          "诉状出现分页控制、样式、自动编号或段落边框")
    return common["finish"](doc, expected)


def render(data):
    check(isinstance(data, dict), "请传入一份文书的数据")
    kind = data.get("文书")
    fields = {k: v for k, v in data.items() if k != "文书"}
    if kind in ("起诉状", "民事起诉状"):
        return complaint(fields)
    if kind not in ("所函", "律师事务所函"):
        forms = runpy.run_path(str(HERE / "scripts" / "filing_forms.py"))
        return forms["fill_form"](kind, fields, common)
    check("程序" not in fields, "所函无需指定程序")
    return common["render_letter"](fields)


def verify(expected, saved):
    # 核查本程序输出及脱敏后的最终文件。正文一致仍须检查信纸、页脚、样式及其关系。
    def parts(buf):
        with ZipFile(BytesIO(buf)) as z:
            return {n: z.read(n) for n in z.namelist() if n.startswith("word/")}
    model, actual = parts(expected), parts(saved)
    bad = [n for n in model.keys() | actual.keys() if model.get(n) != actual.get(n)]
    check(not bad, "成稿与模板填制结果不符，请复核：" + "、".join(sorted(bad)[:5]))
    cp = Document(BytesIO(saved)).core_properties
    check((cp.author, cp.last_modified_by, cp.comments, cp.title, cp.subject, cp.keywords)
          == ("", "", "", "", "", ""), "文档属性不符")


def check_form(original, completed):
    """只读比对另有指定的固定 Word 表样，保留原表自带的选项和分页设置。"""
    from docx.oxml.ns import qn

    def signature(path):
        doc = Document(path)
        sections = [(s.page_width, s.page_height, s.top_margin, s.bottom_margin,
                     s.left_margin, s.right_margin) for s in doc.sections]
        grids = []
        for t in doc.tables:
            widths = tuple(t._tbl.xpath("w:tblGrid/w:gridCol/@w:w"))
            rows = []
            for row in t.rows:
                rows.append(tuple((c.grid_span, c.vMerge) for c in row._tr.tc_lst))
            grids.append((widths, rows))
        flags = Counter()
        for x in doc._element.xpath(".//w:pPr/*"):
            key = x.tag.split("}")[-1]
            if key in {"keepNext", "keepLines", "pageBreakBefore", "numPr", "outlineLvl", "pBdr"}:
                if x.get(qn("w:val"), "1") not in {"0", "false", "off"} or key == "outlineLvl":
                    flags[key] += 1
        return sections, grids, flags

    a, b = signature(original), signature(completed)
    check(a[0] == b[0], "分节、纸张或页边距与原表不一致")
    check(a[1] == b[1], "表格行列、列宽或合并单元格与原表不一致")
    check(not (b[2] - a[2]), "原表之外新增了分页、编号、大纲或边框设置")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help="UTF-8 JSON、标准输入 - 或 --check-form 对照的原表路径")
    parser.add_argument("docx", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--check", action="store_true", help="用本次输入核验生成件，只读")
    mode.add_argument("--check-form", action="store_true", help="原表.docx 填制件.docx，只读比对固定表样结构")
    args = parser.parse_args()
    try:
        check(args.docx.suffix.lower() == ".docx", "请用 .docx 格式")
        if args.check_form:
            check_form(Path(args.source), args.docx)
            print(args.docx)
            return
        raw = sys.stdin.buffer.read() if args.source == "-" else Path(args.source).read_bytes()
        result = render(json.loads(raw.decode("utf-8-sig")))
        if not args.check:
            with args.docx.open("xb") as out:
                out.write(result)
        verify(result, args.docx.read_bytes())
        print(args.docx)
    except (OSError, ValueError, KeyError, TypeError) as e:
        parser.error(str(e))


if __name__ == "__main__":
    main()
