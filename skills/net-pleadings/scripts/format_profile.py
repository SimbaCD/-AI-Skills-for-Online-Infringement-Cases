"""只提取 DOCX 排版参数。在本套件同类空白底稿上应用，绝不以样本制件。"""
import argparse
from collections import Counter, defaultdict
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import tempfile
from zipfile import ZipFile, BadZipFile
from lxml import etree as ET
from docx import Document
from docx.oxml import OxmlElement

ROOT = Path(__file__).resolve().parents[2]
HOME = Path(os.environ.get('LOCALAPPDATA') or Path.home()/'.local/state')
ID = sha256(os.fsencode(os.path.normcase(str(HOME / 'NetSkills')) + '|' +
                        os.path.normcase(str(ROOT)))).hexdigest()[:16]
STORE = HOME/'NetInfringementSkills'/ID/'formats'
GROUPS = {
    'net-identity': ('民事起诉状','调查取证申请书','调查令申请书','追加被告申请书','变更诉讼请求申请书',
                     '撤诉申请','授权委托书','法定代表人身份证明书','送达地址确认书'),
    'net-procedure': ('律师事务所函','人格权侵害禁令申请书','诉前行为保全申请书','诉中行为保全申请书'),
    'net-notice': ('平台律师函',), 'net-pleadings': ('证据目录',)
}
ASSETS = {kind:ROOT/group/'assets'/(kind+('' if kind.endswith('保全申请书') or kind=='人格权侵害禁令申请书' else '模板')+'.docx')
          for group,kinds in GROUPS.items() for kind in kinds}
ALIASES = {'民事起诉状':('起诉状',),'调查取证申请书':('调查收集证据申请书','责令网络服务提供者提供用户身份信息申请书'),
           '律师事务所函':('所函',),'调查令申请书':('律师调查令申请书',),'人格权侵害禁令申请书':('人格权禁令申请书',),
           '平台律师函':('律师函',),'证据目录':('证据清单',),'撤诉申请':('撤诉申请书',),
           '变更诉讼请求申请书':('变更诉请申请书','增加、变更诉讼请求申请书','新增诉讼请求申请书')}
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
FONTS = set('宋体 仿宋 楷体 黑体 方正小标宋简体 方正小标宋_GBK 仿宋_GB2312 楷体_GB2312 方正仿宋_GBK 方正楷体_GBK 方正书宋_GBK 华文宋体 华文中宋 华文仿宋 华文楷体 华文细黑 微软雅黑 等线 新宋体 宋体-简 苹方-简 方正仿宋简体 方正书宋简体 小标宋体 思源宋体 思源黑体 SimSun SimHei KaiTi FangSong Calibri Cambria Arial Aptos'.split()) | {
    'Times New Roman','Arial Unicode MS','Microsoft YaHei','Microsoft YaHei UI','Courier New',
    'Source Han Serif SC','Source Han Sans SC','Noto Serif CJK SC','Noto Sans CJK SC','PingFang SC'}
# 唯一可写的 XML 节点及值域。样式名、自由文本、关系、编号和图形均不在其中。
PARA = {'jc':{'val':{'left','center','right','both','distribute','start','end'}},
        'spacing':{'before':(0,2400),'after':(0,2400),'line':(1,2400),'lineRule':{'auto','exact','atLeast'}},
        'ind':{s:(-3000,6000) for s in ('left','right','firstLine','hanging','leftChars','rightChars','firstLineChars','hangingChars')}}
RUN = {'rFonts':{k:FONTS for k in ('ascii','hAnsi','eastAsia')}, 'sz':{'val':(10,144)},
       'b':{'val':{'0','1'}}, 'i':{'val':{'0','1'}}}
MARGIN = {'pgMar':{k:(240,3600) for k in ('left','right','top','bottom')}}
ROLES = {'标题','正文','当事人','身份信息','事项标题','理由标题','请求','致送','收件人','落款','日期','文号','附件','提交人','提交日期','案由','结语'}
COLUMNS = ('序号','证据名称','证据内容','证明目的','页码')


def require(ok, message):
    if not ok:
        raise ValueError(message)


def allowed(value, rule):
    if isinstance(rule, set):
        return value if value in rule else None
    if isinstance(value, str) and re.fullmatch(r'-?[0-9]{1,5}',value) and rule[0] <= int(value) <= rule[1]:
        return str(int(value))


def attributes(parent, schema):
    result = {}
    if parent is None:
        return result
    for tag, rules in schema.items():
        el = parent.find(W+tag)
        if el is None:
            continue
        for attr, rule in rules.items():
            v = el.get(W+attr)
            if tag in ('b','i'):
                v = '0' if v in ('false','off','0') else '1'
            v = allowed(v,rule)
            if v is not None:
                result[tag+'.'+attr] = v
    return result


def text(p):
    # 仅在本机匹配栏目。不会将原文、样式名或文件名写入返回值。
    return re.sub(r'\s+', '', ''.join(t.text or '' for t in p.iter(W+'t')))


def classify(paras, kind, source):
    titles = (kind,*ALIASES.get(kind,()))
    if not source:
        titles += ('〔标题〕',)
    values = [text(p) for p in paras]
    title = next((i for i,v in enumerate(values[:12]) if v in titles or
                  (kind in ('平台律师函','律师事务所函') and v.endswith(titles[:2]) and len(v)<=42)),None)
    require(title is not None, '未识别到同类文书标题，保留原设置。请选用有明确标题的同类 .docx 样本。')
    phase = '正文'
    for i in range(title,len(values)):
        v = values[i]
        if not v:
            continue
        if i==title: role='标题'
        elif re.fullmatch(r'(诉讼请求|申请事项|请求事项|申请请求)[：:]?',v):
            role,phase='事项标题','请求'
        elif re.fullmatch(r'事实[与和及]?理由[：:]?',v):
            role,phase='理由标题','正文'
        elif v in ('此致','〔致送〕'): role,phase='致送','收件人'
        elif phase=='收件人': role,phase='收件人','落款'
        elif re.match(r'(附件|〔附件〕)',v): role='附件'
        elif re.fullmatch(r'(〔(?:日期|签发日期|落款日期)〕|[0-9０-９〇零○一二三四五六七八九十年月日]{3,16}日)',v): role='日期'
        elif re.match(r'(提交日期|提交人|案由)[：:]',v): role=re.split('[：:]',v,1)[0]
        elif re.match(r'文号|〔文号〕|案号[：:]|^[（(〔\[]\d{4}.{0,30}号$',v): role='文号'
        elif v.startswith(('特此函告','特此证明')): role,phase='结语','落款'
        elif phase=='落款' or re.match(r'具状人|签署人|〔签署〕|单位名称（盖章）|.+：〔署名〕',v): role='落款'
        elif re.match(r'(原告|被告|申请人|被申请人|委托人|受委托人|第三人)[一二三四五六七八九十\d]*[：:]',v): role='当事人'
        elif re.match(r'住所|地址|身份证|统一社会信用|法定代表人[：:]|联系电话|联系方式|委托诉讼代理|〔.{1,8}(?:身份及联系方式|信息)〕',v): role='身份信息'
        elif kind in ('平台律师函','律师事务所函') and v.endswith(('：',':')): role='收件人'
        else: role=phase
        yield paras[i],role


def source_xml(z, name):
    info = z.getinfo(name)
    require(info.file_size <= 12_000_000 and not info.flag_bits & 1, '请提供未加密、篇幅适中的 .docx 样本。')
    node = ET.fromstring(z.read(info),ET.XMLParser(resolve_entities=False,load_dtd=False,no_network=True))
    require(not node.getroottree().docinfo.doctype,'不支持含文档类型声明的文件。')
    return node


def paragraph_style(p, styles, defaults):
    result = dict(defaults)
    def inherit(ref, is_run=False):
        chain=[]
        key = ref.get(W+'val') if ref is not None else (None if is_run else 'Normal')
        while key in styles and len(chain)<12:
            node=styles[key]
            chain.append(node)
            base=node.find(W+'basedOn')
            key=base.get(W+'val') if base is not None else None
        for item in reversed(chain):
            if not is_run:
                result.update(attributes(item.find(W+'pPr'),PARA))
            result.update(attributes(item.find(W+'rPr'),RUN))
    inherit(p.find(W+'pPr/'+W+'pStyle'))
    result.update(attributes(p.find(W+'pPr'),PARA))
    runs=p.findall(W+'r')
    if runs:
        r=max(runs,key=lambda q:len(text(q)))
        inherit(r.find(W+'rPr/'+W+'rStyle'),True)
        result.update(attributes(r.find(W+'rPr'),RUN))
    else:
        result.update(attributes(p.find(W+'pPr/'+W+'rPr'),RUN))
    latin=result.get('rFonts.ascii','')
    if 'rFonts.eastAsia' not in result and (re.search('[\u4e00-\u9fff]',latin) or
            latin in {'SimSun','SimHei','KaiTi','FangSong','Microsoft YaHei'}):
        result['rFonts.eastAsia']=latin
    return result


def extract(sample, kind):
    require(sample.suffix.lower()=='.docx' and sample.is_file(), '请指定一份本机 .docx 样本。')
    with ZipFile(sample) as z:
        doc=source_xml(z,'word/document.xml')
        sheet=source_xml(z,'word/styles.xml') if 'word/styles.xml' in z.namelist() else ET.Element('styles')
    body=doc.find(W+'body')
    require(body is not None,'无法识别 Word 正文。')
    styles={s.get(W+'styleId'):s for s in sheet.findall(W+'style') if s.get(W+'styleId')}
    defaults=attributes(sheet.find(W+'docDefaults/'+W+'pPrDefault/'+W+'pPr'),PARA)
    defaults.update(attributes(sheet.find(W+'docDefaults/'+W+'rPrDefault/'+W+'rPr'),RUN))
    observations=defaultdict(list)
    def collect(p,role):
        if p is None:
            return
        style=paragraph_style(p,styles,defaults)
        if style:
            observations[role].append(tuple(sorted(style.items())))
    for p,role in classify(body.findall(W+'p'),kind,True):
        collect(p,role)
    data={'page':attributes(body.find(W+'sectPr'),MARGIN)}
    if kind=='证据目录':
        rows=[]
        for t in body.findall(W+'tbl'):
            candidate=t.findall(W+'tr')
            if candidate and tuple(text(c) for c in candidate[0].findall(W+'tc'))==COLUMNS:
                rows=candidate
                break
        require(rows,'样本表头与五栏证据目录不一致，未改变原设置。请使用同栏序的样本。')
        widths=[c.get(W+'w','') for c in t.findall(W+'tblGrid/'+W+'gridCol')]
        if len(widths)==5 and all(allowed(s,(150,14000)) for s in widths):
            data['widths']=[int(v) for v in widths]
        for i,row in enumerate(rows[:25]):
            cells=row.findall(W+'tc')
            if len(cells)!=5:
                continue
            for j,cell in enumerate(cells):
                collect(cell.find(W+'p'),('表头' if i==0 else '表身')+str(j))
    data['roles']={role:dict(Counter(items).most_common(1)[0][0]) for role,items in observations.items()}
    require(data['roles'] or data['page'] or data.get('widths'),'没有可以安全复用的格式。')
    return data


def profile(kind):
    require(kind in ASSETS,'请选择套件支持的文书。')
    return STORE/(kind+'.json')


def learn(kind, sample, replace=False):
    path=profile(kind)
    require(replace or not path.exists(),'已有同类格式。用户确认替换后才可使用 --replace。')
    data=extract(sample,kind)
    path.parent.mkdir(parents=True, exist_ok=True)
    require(not path.resolve().is_relative_to(ROOT) and not path.is_symlink(),'请检查本地格式目录。')
    raw=json.dumps(data,ensure_ascii=False,sort_keys=True).encode()
    if replace:
        with tempfile.NamedTemporaryFile(dir=STORE,delete=False) as f:
            tmp=Path(f.name)
            f.write(raw)
        try:
            os.replace(tmp,path)
        finally:
            tmp.unlink(missing_ok=True)
    else:
        with path.open('xb') as f:
            f.write(raw)
    return {'文书':kind,'已提取':list(data['roles']),'页边距':bool(data['page']),'列宽':bool(data.get('widths'))}


def write_attrs(parent, values, schema):
    for tag,rules in schema.items():
        picked={attr:v for attr,rule in rules.items()
                if (v:=allowed(values.get(tag+'.'+attr),rule)) is not None}
        if not picked:
            continue
        getter=getattr(parent,'get_or_add_'+tag,None)
        el=getter() if getter else parent.find(W+tag)
        if el is None:
            el=OxmlElement('w:'+tag)
            parent.append(el)
        if tag=='ind':
            for attr in ('firstLine','hanging','firstLineChars','hangingChars'):
                el.attrib.pop(W+attr,None)
            for attr in ('left','right'):
                if attr in picked:
                    el.attrib.pop(W+attr+'Chars',None)
        if tag=='spacing':
            for k in ('before','after'):
                if k in picked:
                    for suffix in ('Lines','Autospacing'):
                        el.attrib.pop(W+k+suffix,None)
        for attr,v in picked.items():
            if tag=='rFonts':
                el.attrib.pop(W+attr+'Theme',None)
            el.set(W+attr,v)


def apply_paragraph(p, values):
    if not values:
        return
    props=p.get_or_add_pPr()
    write_attrs(props,values,PARA)
    mark=props.find(W+'rPr')
    if mark is not None:
        write_attrs(mark,values,RUN)
    runs=p.findall(W+'r')
    if not runs:
        runs=[OxmlElement('w:r')]
        p.append(runs[0])
    for run in runs:
        write_attrs(run.get_or_add_rPr(),values,RUN)


def load_template(path):
    path=Path(path)
    kind=next((k for k,v in ASSETS.items() if path==v),None)
    require(kind is not None,'只能从套件的同类底稿制件。')
    doc=Document(path)
    file=profile(kind)
    if not file.is_file():
        return doc
    data=json.loads(file.read_text(encoding='utf8'))
    section=doc._element.body.find(W+'sectPr')
    if section is not None:
        write_attrs(section,data.get('page',{}),MARGIN)
    styles=data['roles']
    for p,role in classify([p._p for p in doc.paragraphs],kind,False):
        apply_paragraph(p,styles.get(role))
    if kind=='证据目录':
        table=doc.tables[0]
        widths=data.get('widths',[])
        if len(widths)==5 and all(type(v) is int and 150<=v<=14000 for v in widths):
            from docx.shared import Twips
            s=doc.sections[0]
            span=round((s.page_width-s.left_margin-s.right_margin)/635)
            require(3500<=span<=18000, '表格可用宽度异常，请检查页边距。')
            sizes=[round(span*v/sum(widths)) for v in widths]
            sizes[-1]+=span-sum(sizes)
            table.autofit=False
            for j,col in enumerate(table.columns):
                col.width=Twips(sizes[j])
                for c in col.cells:
                    c.width=Twips(sizes[j])
        for i,row in enumerate(table.rows):
            for j,cell in enumerate(row.cells):
                for p in cell.paragraphs:
                    apply_paragraph(p._p,styles.get(('表头' if i==0 else '表身')+str(j)))
    return doc


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    sub=parser.add_subparsers(dest='cmd',required=True)
    for name in ('learn','prepare','reset','list'):
        cli=sub.add_parser(name)
        if name!='list':
            cli.add_argument('kind',choices=ASSETS)
        if name=='learn':
            cli.add_argument('sample',type=Path)
            cli.add_argument('--replace',action='store_true')
        if name=='prepare':
            cli.add_argument('output',type=Path)
    args=parser.parse_args()
    try:
        if args.cmd=='list':
            result={'已设格式':[k for k in ASSETS if profile(k).is_file()],'支持的文书':list(ASSETS)}
        elif args.cmd=='learn':
            result=learn(args.kind,args.sample,args.replace)
        elif args.cmd=='reset':
            path=profile(args.kind)
            require(not path.is_symlink() and not path.resolve().is_relative_to(ROOT),'请检查本地格式目录。')
            path.unlink(missing_ok=True)
            result={'已恢复内置格式':args.kind}
        else:
            require(args.output.suffix.lower()=='.docx' and not args.output.exists() and
                    not args.output.resolve().is_relative_to(ROOT),'请在安装目录以外指定新 .docx 文件。')
            doc=load_template(ASSETS[args.kind])
            with args.output.open('xb') as f:
                doc.save(f)
            result={'文书':args.kind,'使用个人格式':profile(args.kind).is_file()}
        print(json.dumps(result,ensure_ascii=False))
    except ValueError as exc:
        if type(exc) is ValueError and str(exc).startswith(('已有同类格式','未识别到同类','样本表头','请指定一份','没有可以安全')):
            parser.exit(1,str(exc)+'\n')
        parser.exit(1,'格式未能处理，请核对文书和样本类型。原始样本未改动。\n')
    except (KeyError,TypeError,AttributeError,ET.XMLSyntaxError,OSError,BadZipFile,RuntimeError):
        parser.exit(1,'未完成。请核对样本文书种类、文件格式及权限。已有同类格式时需明确选择替换。原始样本未改动。\n')


if __name__=='__main__':
    main()
