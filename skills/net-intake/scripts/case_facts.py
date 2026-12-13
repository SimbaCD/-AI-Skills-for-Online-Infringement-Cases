"""按行、正文段落或PDF 页内文本行定位本案原文。"""
import argparse
import json
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile
NAME = "案件事实与原文.md"
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
def need(test, message):
    if not test:
        raise ValueError(message)

def one(x):
    need(isinstance(x, str) and x.strip() and not re.search(r"[\x00-\x1f]",x), "缺少单行信息或含控制字符")
    return x

def source(folder, name):
    rel=Path(one(name))
    need(not rel.is_absolute() and not rel.drive and ".." not in rel.parts, "请使用本案目录内的相对文件名")
    p=(folder/rel).resolve(strict=True)
    need(p.is_relative_to(folder) and p.is_file() and p!=folder/NAME, "所指文件不属于本案原件")
    return p

def numbered(n):
    need(type(n) is int and n>0, "行、段、页、块从 1 起算")
    return n

def docx_paras(p):
    with ZipFile(p) as z:
        body=ET.fromstring(z.read("word/document.xml")).find(WORD+"body")
    need(body is not None, "Word 正文不存在")
    ps=body.findall(WORD+"p")
    out=[]
    for par in ps:
        if any(e.tag.startswith(WORD) and e.tag[len(WORD):] in {
              "ins","del","moveFrom","moveTo","fldSimple","fldChar","instrText",
              "drawing","object","pict","vanish","footnoteReference","endnoteReference",
              "sym","softHyphen","noBreakHyphen","numPr","ruby","alternateContent"} for e in par.iter()):
            out.append(None)
        else:
            out.append("".join((e.text or "") if e.tag==WORD+"t" else
                       "\t" if e.tag==WORD+"tab" else "\n" if e.tag in (WORD+"br",WORD+"cr") else ""
                       for e in par.iter()))
    return out

def units(p, kind, page, cache):
    key=(p,kind,page)
    if key not in cache:
        if kind=="文本":
            need(p.suffix.lower() in (".txt",".md",".srt",".vtt",".log",".csv"),"请提供 UTF-8 文本原件")
            raw=p.read_bytes().decode("utf-8-sig")
            # Each range includes the original internal line separators, excluding the last delimiter.
            cache[key]=re.findall(r"[^\r\n]*(?:\r\n|\n|\r|$)",raw)[:-1]
        elif kind=="Word":
            need(p.suffix.lower()==".docx","请选择 DOCX 原件")
            cache[key]=docx_paras(p)
        elif kind=="PDF":
            import pypdfium2 as pdfium
            try:
                from contextlib import closing
                with closing(pdfium.PdfDocument(p)) as pdf:
                    need(numbered(page)<=len(pdf), "PDF 页码越界")
                    sheet=pdf[page-1]
                    try:
                        text=sheet.get_textpage()
                        try:
                            raw=text.get_text_bounded()
                        finally:
                            text.close()
                    finally:
                        sheet.close()
            except pdfium.PdfiumError as exc:
                raise ValueError("PDF 无法读取，请检查文件或使用已获授权的可读副本") from exc
            cache[key]=[s for s in raw.splitlines() if s.strip()]
        else:
            raise ValueError("不支持这种直接提取方式")
    return cache[key]

def run():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("folder",type=Path,help="案件根目录")
    sub=ap.add_subparsers(dest="action",required=True)
    a=sub.add_parser("locate",help="显示原件内指定范围的行、段或 PDF 页内文本行，辅助定位")
    a.add_argument("kind",choices=["文本","Word","PDF"])
    a.add_argument("file")
    a.add_argument("--page",type=int)
    a.add_argument("--start",type=int,default=1)
    a.add_argument("--end",type=int)
    args=ap.parse_args()
    folder=args.folder.resolve(strict=True)
    if args.action=="locate":
        p=source(folder,args.file)
        items=units(p,args.kind,args.page,{})
        a=numbered(args.start);b=numbered(args.end) if args.end is not None else a+19
        need(a<=b and a<=len(items),"指定区间内没有文字")
        for i,item in enumerate(items[a-1:b],a):
            print(i,json.dumps(item,ensure_ascii=False))
        return
if __name__=="__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        run()
    except (OSError,ValueError,TypeError,KeyError,ImportError,BadZipFile,ET.ParseError) as e:
        sys.exit("原文核对未通过："+str(e))
