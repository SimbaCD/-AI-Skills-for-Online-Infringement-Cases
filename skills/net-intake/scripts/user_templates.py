"""把使用者选定的段落版式应用到套件的空白底稿。永不把样稿当作输出底稿。"""
import argparse
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
import sys

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

sys.path.insert(0, str(Path(__file__).resolve().parent))
import github_update as g
from update_manager import STORE, checked_path, install_lock, replace_file

PARAGRAPH = {'jc':['val'], 'spacing':['before','after','line','lineRule'],
             'ind':['left','right','firstLine','hanging','firstLineChars','hangingChars']}
FONT = {'rFonts':['ascii','hAnsi','eastAsia','cs'], 'sz':['val'],
        'b':['val'], 'i':['val'], 'color':['val']}


def catalog():
    meta = g.manifest((g.ROOT/g.INFO).read_bytes())
    return {Path(k).stem.removesuffix('模板'): g.ROOT/k for k in meta['files']
            if '/assets/' in k and k.endswith('.docx')}


def paragraphs(doc):
    return [Paragraph(p, doc) for p in doc._element.body.xpath(
        './/w:p[not(ancestor::w:txbxContent or ancestor::w:del or ancestor::w:ins)]')]


def styles(style):
    chain = []
    while style is not None and len(chain) < 20:
        chain.append(style.element)
        style = style.base_style
    return chain[::-1]


def transfer(sources, target, kind, allowed):
    for tag, attrs in allowed.items():
        values = {}
        for src in sources:
            child = src.find(qn('w:'+kind)+'/'+qn('w:'+tag))
            if child is not None:
                if tag in ('i','b'):
                    values['val'] = child.get(qn('w:val'), '1')
                for a in attrs:
                    value = child.get(qn('w:'+a))
                    if value and len(value) <= 80:
                        values[a] = value
        if values:
            previous = target.find(qn('w:'+tag))
            if previous is not None:
                target.remove(previous)
            node = getattr(target, 'get_or_add_'+tag)()
            for a, value in values.items():
                node.set(qn('w:'+a), value)


def format_paragraph(src, dst):
    base = styles(src.style)
    transfer(base+[src._p], dst._p.get_or_add_pPr(), 'pPr', PARAGRAPH)
    run = max(src.runs, key=lambda r:len(r.text.strip()), default=None)
    if run is not None:
        base += styles(run.style)+[run._r]
    if not dst.runs:
        dst.add_run()
    for target in dst.runs:
        transfer(base, target._r.get_or_add_rPr(), 'rPr', FONT)


def inspect(base, sample):
    source = paragraphs(Document(sample))
    return {'底稿段落':{i:p.text for i,p in enumerate(paragraphs(Document(base)),1)},
            '样稿段落字数':{i:len(p.text) for i,p in enumerate(source,1)}}


def preview(base, sample, mapping):
    expected = g.manifest((g.ROOT/g.INFO).read_bytes())['files'][base.relative_to(g.ROOT).as_posix()]
    blank = base.read_bytes()
    g.require(sha256(blank).hexdigest() == expected, '内置底稿已经改动，请先核实，勿覆盖。')
    src, dst = Document(sample), Document(BytesIO(blank))
    left, right = paragraphs(src), paragraphs(dst)
    original = [p.text for p in right]
    g.require(isinstance(mapping,dict) and mapping and set(mapping) <= {'段落','页面'}, '请指定段落映射或页面。')
    pairs = mapping.get('段落',{})
    g.require(isinstance(pairs,dict) and type(mapping.get('页面',False)) is bool
              and (pairs or mapping.get('页面')), '缺少段落对应关系或页面选项。')
    for target, source in pairs.items():
        g.require(target.isdecimal() and 1 <= int(target) <= len(right) and type(source) is int
                  and 1 <= source <= len(left), '段落编号无效，请从 1 开始对照。')
        format_paragraph(left[source-1], right[int(target)-1])
    if mapping.get('页面'):
        g.require(len(src.sections)==1, '样稿有多个节，请指定单节样稿或只映射段落。')
        for sec in dst.sections:
            for attr in ('orientation','page_width','page_height','top_margin','bottom_margin',
                         'left_margin','right_margin','header_distance','footer_distance'):
                value = getattr(src.sections[0], attr)
                if value is not None:
                    setattr(sec, attr, value)
    buf = BytesIO()
    dst.save(buf)
    data = buf.getvalue()
    g.require([p.text for p in paragraphs(Document(BytesIO(data)))] == original, '底稿文字或字段发生变化。')
    token = sha256(data).hexdigest()
    with install_lock():
        path = checked_path(STORE, 'templates/'+base.stem+'/'+expected+'/'+token+'.docx')
        if not path.exists():
            replace_file(path, data)
        g.require(path.read_bytes() == data, '预览已发生变化，请重新制作。')
    return dict(预览=str(path), 确认编号=token, 已映射段落=len(pairs), 已启用=False)


def profile(base, token):
    g.require(re.fullmatch('[a-f0-9]{64}', token), '预览编号不符。')
    key = sha256(base.read_bytes()).hexdigest()
    path = checked_path(STORE, 'templates/'+base.stem+'/'+key+'/'+token+'.docx')
    g.require(path.is_file() and sha256(path.read_bytes()).hexdigest()==token,
              '个人模板或内置底稿已变化，请重新预览确认。')
    return path


def select(base):
    try:
        pointer = checked_path(STORE, 'templates/'+base.stem+'/active')
        if not pointer.exists():
            return base
        return profile(base, pointer.read_text(encoding='ascii').strip())
    except (ValueError, OSError) as exc:
        print('个人模板不可用，本次改用内置底稿。请复核：'+str(exc), file=sys.stderr)
        return base


def main():
    types = catalog()
    cli = argparse.ArgumentParser(description=__doc__)
    sub = cli.add_subparsers(dest='action', required=True)
    sub.add_parser('list')
    for action in ('inspect','preview','enable','disable','resolve'):
        parser = sub.add_parser(action)
        parser.add_argument('kind', choices=sorted(types))
        if action in ('inspect','preview'):
            parser.add_argument('sample', type=Path)
        if action=='preview':
            parser.add_argument('mapping', type=Path)
        if action=='enable':
            parser.add_argument('--confirm', required=True)
    args = cli.parse_args()
    if args.action=='list':
        result = {k:('个人模板' if select(p)!=p else '内置底稿') for k,p in types.items()}
    else:
        base = types[args.kind]
        if args.action=='inspect':
            result = inspect(base, args.sample)
        elif args.action=='preview':
            result = preview(base,args.sample,json.loads(args.mapping.read_text(encoding='utf-8-sig')))
        else:
            pointer = checked_path(STORE, 'templates/'+base.stem+'/active')
            if args.action in ('enable','disable'):
                with install_lock():
                    if args.action=='enable':
                        profile(base, args.confirm)
                        replace_file(pointer,args.confirm.encode('ascii'))
                    else:
                        pointer.unlink(missing_ok=True)
            result = {'当前模板':str(select(base))}
    print(json.dumps(result,ensure_ascii=False,indent=2))


if __name__=='__main__':
    main()
