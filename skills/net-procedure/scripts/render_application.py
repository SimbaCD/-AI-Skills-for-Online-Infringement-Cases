"""将律师选定的程序和已经写好的段落填进相应 Word 模板。"""
import argparse
from copy import deepcopy
from datetime import datetime, timezone
from io import BytesIO
import json
from pathlib import Path
import re
import runpy
import sys
from zipfile import ZipFile

from docx import Document
from docx.text.paragraph import Paragraph

load_template = runpy.run_path(str(Path(__file__).resolve().parents[2]/"net-pleadings"/"scripts"/"format_profile.py"))["load_template"]

NAMES = {"禁令": "人格权侵害禁令申请书", "诉前": "诉前行为保全申请书", "诉中": "诉中行为保全申请书"}
LAW = {"禁令": "第九百九十七条", "诉前": "第一百零四条", "诉中": "第一百零三条"}
COMMON = {"程序","申请人","被申请人","代理人","请求事项","争议经过","行为依据","损害及措施","法院","审阅稿法院留空","署名","日期","附件","结语"}
BAD = re.compile(r"待补(?:充|正)?(?:[：:】〕。，\s]|$)|日期待补|待核实|待核(?:[：:】〕。，\s]|$)|待确认|待填写|请填写|待完善|待提供|证据缺口|起草提示|仅供参考|(?<!\w)XXX(?!\w)|×{2,}|<(?:姓名|主体|法院|署名|身份|住所|日期|联系方式|账号|请填)[^>]*>|\{\{.+?\}\}|【(?:请填|待填|待补|待核).*?】")
NUM = re.compile(r"^\s*(?:[一二三四五六七八九十百]+[、.]|[0-9]+[.、．]|[（(][0-9一二三四五六七八九十]+[）)])")

def check(ok, message):
    if not ok:
        raise ValueError(message)

def line(value, key):
    check(isinstance(value, str) and value.strip(), key+"须为非空文字")
    check(not any(c in value for c in "\r\n\t") and not BAD.search(value), key+"含换行、占位或内部提示")
    check(not re.match(r"^(?:[#>*]|备注[：:]|注[：:]|说明[：:])", value.strip()),key+"含未清理的格式标记或说明")
    return value.strip()

def lines(data, key, required=True):
    if key not in data and not required:
        return []
    v = data.get(key)
    if isinstance(v,str):
        v = [v]
    check(isinstance(v,list) and v, key+"需要填写")
    return [line(i,key) for i in v]

def number(n):
    check(0 < n < 100, "多人或多项申请超出内置编号范围，请按本案格式编排")
    words="零一二三四五六七八九"
    return words[n] if n<10 else (words[n//10] if n>=20 else "")+"十"+(words[n%10] if n%10 else "")

def court_name(data):
    blank=data.get("审阅稿法院留空",False)
    check(isinstance(blank,bool),"审阅稿法院留空须为布尔值")
    if blank:
        check("法院" not in data and data.get("程序")!="诉中","已指定法院或诉中保全不能同时要求法院留空")
        return ""
    court=line(data.get("法院"),"法院")
    # 名称校验不判断管辖。初稿可使用有依据的首选法院。
    check(court.endswith("法院") and court.count("法院")==1 and court not in {"法院","人民法院","基层人民法院","中级人民法院","高级人民法院","互联网法院","铁路运输法院"}
          and not re.search(r"待定|待选|待查|拟选|暂定|候选|有管辖权|所在地|住所地|居住地|侵权行为地|侵权结果地|受诉法院|受理法院|某|[×XＸ_？?]|[、，,；;／/【】〔〕]|法院或",court),
          "请填写一家拟送法院的正式全称")
    return court

def render_letter(data):
    fields={"程序","法院","审阅稿法院留空","律所全称","文号","案件表述","律师","委托人","代理阶段","落款日期"}
    check(not set(data)-fields,"所函中出现非模板字段")
    template=Path(__file__).resolve().parents[1]/"assets"/"律师事务所函模板.docx"
    doc=load_template(template)
    subs={k:line(data.get(k),k) for k in ("律所全称","案件表述","律师","委托人")}
    subs["法院"]=court_name(data)
    check(subs["法院"] or not subs["案件表述"].startswith(("你院受理","贵院受理","贵院已受理","你院已受理")),"所函法院留空时不得称已受理")
    check(not subs["案件表述"].endswith(("。","，",",")),"案件表述末尾不加标点")
    subs["代理阶段"]=line(data["代理阶段"],"代理阶段") if "代理阶段" in data else ""
    subs["文号"]=line(data["文号"],"文号") if "文号" in data else ""
    subs["落款日期"]=line(data["落款日期"],"落款日期") if "落款日期" in data else "    年    月    日"
    pattern=re.compile(r"〔([^〔〕]+)〕")
    check([p.text for p in doc.paragraphs][2:3]==["〔法院〕："],"所函收件行不符合模板")
    check(sorted(pattern.findall("".join(p.text for p in doc.paragraphs)))==sorted(subs),"所函模板字段已变动")
    expected=[]
    for p in doc.paragraphs:
        value=pattern.sub(lambda m:subs[m[1]],p.text)
        if p.text=="〔法院〕：" and not subs["法院"]:value=""
        expected.append(value)
        if p.text!=value:
            check(len(p.runs)==1,"所函字段格式已变化，须按实际模板填制")
            p.runs[0].text=value
    return finish(doc,expected)

def render(data):
    check(isinstance(data,dict), "输入应为一个对象")
    kind=data.get("程序")
    if kind=="所函":return render_letter(data)
    check(kind in NAMES, "程序选禁令、诉前或诉中")
    extra=set(data)-COMMON-({"在审案件"} if kind=="诉中" else set())-({"担保"} if kind!="禁令" else set())
    check(not extra, "该程序不能使用这些字段："+'、'.join(sorted(extra)))
    title=NAMES[kind]
    template=Path(__file__).resolve().parents[1]/"assets"/(title+".docx")
    doc=load_template(template)
    pp=list(doc.paragraphs)
    check(pp[0].text==title and LAW[kind] in pp[-5].text and pp[-4].text=="此致","模板与程序不符")
    markers=set(re.findall(r"〔[^〕]+〕", "\n".join(p.text for p in pp)))
    slots={p.text:p for p in pp}
    expected=[title]
    def add(proto, value, before=None):
        new=deepcopy(proto._p)
        (proto if before is None else before)._p.addprevious(new)
        p=Paragraph(new,proto._parent)
        check(len(p.runs)==1,"底稿格式已改变")
        p.runs[0].text=value
        expected.append(value)
        return p
    def remove(p):
        p._p.getparent().remove(p._p)
    def replace(p,values):
        for value in values:add(p,value)
        remove(p)
    signers=[]
    for role in ("申请人","被申请人"):
        people=data.get(role)
        check(isinstance(people,list) and people, role+"须逐人填写")
        name_slot=slots[role+"：〔"+role+"姓名或名称〕"]
        info_slot=slots["〔"+role+"身份及联系方式〕"]
        for i,person in enumerate(people,1):
            check(isinstance(person,dict) and set(person)=={"名称","信息"},role+"每人填写名称和信息")
            name=line(person["名称"],role)
            if role=="被申请人":
                check(not re.fullmatch(r".*(?:账号|帐号|用户|昵称).{0,100}(?:实际使用人|实际控制人|实际使用者|运营者|发布者)[。 ]*",name),
                      "请核实被申请人，不能仅用账号角色代替具体主体。法院明确接受特殊列法时按该院要求办理")
            ident=role+(number(i) if len(people)>1 else "")+"："+name
            if role=="申请人":signers.append(ident)
            add(name_slot,ident)
            for item in lines(person,"信息"):
                add(info_slot,item,before=name_slot)
        remove(name_slot); remove(info_slot)
        if role=="申请人":replace(slots["〔代理人信息〕"],lines(data,"代理人",False))
    idx=next(i for i,p in enumerate(pp) if p.text=="请求事项：")
    req=lines(data,"请求事项")
    check(len(req)==len(set(req)), "请求事项存在重复")
    check(not any(NUM.match(x) for x in req),"请求由程序统一编号，请去掉手工序号")
    expected.append("请求事项：")
    replace(pp[idx+1],[(number(i)+"、" if len(req)>1 else "")+x for i,x in enumerate(req,1)])
    expected.append("事实和理由：")
    keys=(["在审案件"] if kind=="诉中" else [])+["争议经过","行为依据","损害及措施"]+(["担保"] if kind!="禁令" else [])
    check(len(pp[idx+3:-5])==len(keys),"模板段落与本程序不符")
    for p,k in zip(pp[idx+3:-5],keys):
        values=lines(data,k,k!="担保" or kind=="诉前")
        if k=="担保" and kind=="诉前":
            check(not any(re.search("未提供|尚未|拟申请|免予担保|无须担保|无需担保|愿意提供|愿按|将按",v) for v in values),"核实诉前担保的实际安排，不能仅写意向或免保")
        replace(p,values)
    conclusion=line(data.get("结语",pp[-5].text),"结语")
    check(LAW[kind] in conclusion and not any(v in conclusion for k,v in LAW.items() if k!=kind),"结语须核对所选程序的法律依据")
    pp[-5].runs[0].text=conclusion
    expected.extend([conclusion,"此致"])
    court=court_name(data)
    add(pp[-3],court);remove(pp[-3])
    if "署名" in data:signers=lines(data,"署名")
    for item in signers:add(pp[-2],item)
    remove(pp[-2])
    date=line(data["日期"],"日期") if "日期" in data else "    年    月    日"
    add(pp[-1],date)
    for j,item in enumerate(lines(data,"附件",False),1):
        add(pp[-3],("附件：" if j==1 else "")+item,before=pp[-1])
    remove(pp[-1])
    actual=[p.text for p in doc.paragraphs]
    check(expected==actual,"内容或顺序异常")
    check(not any(x in "\n".join(actual) for x in markers),"仍有未替换的模板栏目")
    check(not doc._element.xpath(".//w:pPr/w:keepNext|.//w:pPr/w:keepLines|.//w:pPr/w:pageBreakBefore|.//w:pPr/w:numPr"),
          "底稿含有额外段落分页或列表设置，请先核对格式")
    return finish(doc,expected)

def finish(doc,expected):
    cp=doc.core_properties
    cp.author="";cp.last_modified_by=""
    cp.title=cp.subject=cp.keywords=cp.comments=cp.category=cp.identifier=cp.content_status=cp.version=""
    cp.created=cp.modified=datetime.now(timezone.utc).replace(microsecond=0)
    cp.revision=1
    b=BytesIO();doc.save(b)
    result=b.getvalue()
    with ZipFile(BytesIO(result)) as z:
        check(not z.testzip() and "word/comments.xml" not in z.namelist(),"Word 文件结构异常")
    saved=Document(BytesIO(result))
    check([p.text for p in saved.paragraphs]==expected,"落盘前文字回读异常")
    check((saved.core_properties.author,saved.core_properties.last_modified_by,saved.core_properties.comments)==("","",""),"文档属性异常")
    return result

def change_recipient(path,old,new):
    """只改本工具底稿的收件段。已有正文、旧案院名和页眉页脚均保留。"""
    new=court_name({"法院":new})
    old="" if old=="-" else court_name({"法院":old})
    check(old!=new,"拟送法院未变化")
    check(path.suffix.lower()==".docx","改送法院须提供当前 Word 审阅稿")
    with ZipFile(path) as z:
        check(not any(n.startswith("_xmlsignatures/") for n in z.namelist()),"不能改动带数字签名的文件")
    doc=Document(path)
    pp=doc.paragraphs
    before=[p.text for p in pp]
    if before and before[0] in NAMES.values():
        check(before.count("此致")==1,"无法唯一定位申请书收件行")
        index=before.index("此致")+1
        suffix=""
    else:
        check(len(pp)==7 and before[0]=="律师事务所函" and before[4]=="特此函告。","请按实际所函模板定位收件行")
        index=2
        suffix="："
    check(index<len(pp) and before[index]==(old+suffix if old else ""),"收件法院与原稿不符，未改动")
    p=pp[index]
    check(p.runs and not p._p.xpath(".//w:ins|.//w:del|.//w:fldChar|.//w:hyperlink|.//w:drawing|.//w:br|.//w:bookmarkStart|.//w:commentRangeStart"),
          "收件行有特殊格式或修订，请逐项处理")
    runs=[r for r in p.runs if r.text] or [p.runs[0]]
    runs[0].text=new+suffix
    for r in runs[1:]:r.text=""
    before[index]=new+suffix
    cp=doc.core_properties
    cp.last_modified_by=""
    cp.modified=datetime.now(timezone.utc).replace(microsecond=0)
    cp.revision=max(cp.revision or 0,1)+1
    buf=BytesIO();doc.save(buf)
    saved=Document(BytesIO(buf.getvalue()))
    check([p.text for p in saved.paragraphs]==before,"改送法院影响了其他段落")
    return buf.getvalue()

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source",help="UTF-8 JSON 文件、- 从标准输入读取，或改送时的原稿路径")
    ap.add_argument("output",type=Path,help="新的 .docx 文件")
    ap.add_argument("--改送法院",dest="recipient",nargs=2,metavar=("原法院","新法院"),help="仅更换申请书或所函的收件行，原院名留空时用 -")
    args=ap.parse_args()
    try:
        check(args.output.suffix.lower()==".docx","输出文件须为 .docx")
        if args.recipient:
            result=change_recipient(Path(args.source),*args.recipient)
        else:
            raw=sys.stdin.buffer.read() if args.source=="-" else Path(args.source).read_bytes()
            data=json.loads(raw.decode("utf-8-sig"))
            result=render(data)
        with args.output.open("xb") as f:f.write(result)
        check(args.output.read_bytes()==result,"写入后文件发生变化")
        print(args.output)
    except (ValueError,OSError,KeyError,TypeError) as e:
        ap.error(str(e))

if __name__=="__main__":
    main()
