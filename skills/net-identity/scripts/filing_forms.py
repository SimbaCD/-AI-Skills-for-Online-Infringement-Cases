"""平台案的申请书和立案手续。仅向对应 Word 模板填入本次委托的内容。"""
from copy import deepcopy
from pathlib import Path
import re

from docx.text.paragraph import Paragraph

ASSETS = Path(__file__).resolve().parents[1] / "assets"
# 同一版式可以有不同的文书名称；程序不替律师选择申请路径。
MODELS = {
    "调查取证申请书": "调查取证申请书",
    "调查收集证据申请书": "调查取证申请书",
    "责令网络服务提供者提供用户身份信息申请书": "调查取证申请书",
    "调查令申请书": "调查令申请书",
    "律师调查令申请书": "调查令申请书",
    "追加被告申请书": "追加被告申请书",
    "变更诉讼请求申请书": "变更诉讼请求申请书",
    "新增诉讼请求申请书": "变更诉讼请求申请书",
    "增加、变更诉讼请求申请书": "变更诉讼请求申请书",
    "撤诉申请": "撤诉申请",
    "撤诉申请书": "撤诉申请",
    "授权委托书": "授权委托书",
    "法定代表人身份证明书": "法定代表人身份证明书",
    "送达地址确认书": "送达地址确认书",
}
SLOT = re.compile(r"〔([^〕]+)〕")
DATE_BLANK = "    年    月    日"


def fill_form(kind, fields, common):
    check, line, lines = (common[k] for k in ("check", "line", "lines"))
    check(kind in MODELS, "文书名称没有匹配的版式，请核对制件说明或使用指定原表")
    model = MODELS[kind]
    doc = common["load_template"](ASSETS / (model + "模板.docx"))
    data = dict(fields)
    keys = {k for p in doc.paragraphs for k in SLOT.findall(p.text)}
    valid = keys - {"标题", "致送", "联系信息"}
    if "法院" in keys and model != "撤诉申请":
        valid.add("审阅稿法院留空")
    if model == "送达地址确认书":
        valid.add("简式")
    check(not set(data) - valid, "本类文书未识别的字段：" + "、".join(sorted(set(data) - valid)))
    values = {"标题": [kind]}

    def single(k, required=False):
        if k in data or required:
            values[k] = [line(data.get(k), k)]

    def many(k, required=False):
        values[k] = lines(data, k, required=required)

    def signature(k):
        if "署名" in data:
            single("署名")
        else:
            values["署名"] = values[k]
        check(not values["署名"][0].startswith((k + "：", k + ":")), "署名不重复填写栏目名称")

    agents = []
    if "申请人" in keys:
        single("申请人", True)
        check(not values["申请人"][0].startswith(("申请人：", "申请人:")), "申请人只填姓名或名称")
        many("申请人信息")
        signature("申请人")
        if model == "撤诉申请":
            many("正文", True)
            if "法院" in data:
                values["致送"] = ["此致"]
                values["法院"] = [common["court_name"](data)]
        else:
            values["法院"] = [common["court_name"](data)]
            many("请求事项", True)
            many("事实与理由", True)
            single("案号")
            if "案号" in data:
                check(not values["案号"][0].startswith(("案号", "案件编号")), "案号只填编号")
            if model == "追加被告申请书":
                many("拟追加被告", True)
                many("拟追加被告信息")
                check(len(values["拟追加被告"]) == 1 or not values["拟追加被告信息"],
                      "多人时将每人的身份信息与该人逐项写在一起，避免串行")
            for k in ("调取单位信息", "案件经过", "其他当事人", "持令人信息", "收件方式"):
                if k in keys:
                    many(k, k == "持令人信息")
    elif model == "授权委托书":
        single("委托人", True)
        check(not values["委托人"][0].startswith(("委托人：", "委托人:")), "委托人只填姓名或名称")
        many("委托人信息")
        items = data.get("受委托人")
        if isinstance(items, dict):
            items = [items]
        check(isinstance(items, list) and items, "受委托人按人分列")
        for item in items:
            check(isinstance(item, dict) and set(item) <= {"姓名及身份", "联系信息"}, "请按人填写姓名及身份、联系信息")
            who = line(item.get("姓名及身份"), "姓名及身份")
            check(not who.startswith(("受委托人：", "受托人：")), "受委托人无需重复栏目名")
            agents.append((who, lines(item, "联系信息", required=False)))
        many("委托事项", True)
        many("授权对象")
        many("代理权限")
        if not values["代理权限"]:
            values["代理权限"] = ["代理权限："]
        many("委托期限")
        signature("委托人")
    elif model == "法定代表人身份证明书":
        single("单位名称", True)
        single("证明内容", True)
        check("特此证明" not in values["证明内容"][0], "模板已有特此证明")
    elif model == "送达地址确认书":
        check(data.get("简式") is True, "请先查本案法院原表。仅采用简式确认书时传入简式为 true")
        many("案件信息", True)
        many("送达信息", True)
        check(not any(re.search(r"电子送达|同意.*送达|电子邮[件箱]|微信号|接收短信", x)
                      for x in values["案件信息"] + values["送达信息"]), "电子送达意向和电子地址须单独填写")
        consent = data.get("电子送达")
        check(consent in (None, "同意", "不同意"), "电子送达只能采用当事人已确认的选择")
        check(consent == "同意" or "电子地址" not in data, "未明确同意电子送达，不填电子地址")
        if consent:
            values["电子送达"] = ["是否同意电子送达：" + consent]
        many("电子地址")
        single("签署")
    if "附件" in keys:
        many("附件")
    single("日期")
    if "日期" not in values and (model != "送达地址确认书" or "签署" in values):
        values["日期"] = [DATE_BLANK]

    body = doc._element.body
    original = list(doc.paragraphs)
    expected = []

    def append(sample, value=None):
        p = Paragraph(deepcopy(sample._p), doc)
        if value is not None:
            check(len(p.runs) == 1 and len(SLOT.findall(p.text)) == 1, "模板字段已变化")
            p.runs[0].text = SLOT.sub(lambda _: value, p.text, count=1)
        expected.append(p.text)
        body.insert_element_before(p._p, "w:sectPr")

    for i, sample in enumerate(original):
        body.remove(sample._p)
        m = SLOT.search(sample.text)
        if not m:
            append(sample)
        elif m[1] == "受委托人":
            check(original[i+1].text == "〔联系信息〕", "请核实受委托人的联系方式段")
            for who, contacts in agents:
                append(sample, who)
                for text in contacts:
                    append(original[i+1], text)
        elif m[1] != "联系信息":
            for text in values.get(m[1], []):
                append(sample, text)
    check(expected[0] == kind, "套用的文书名称有误")
    # 只查格式性留白。证据原话中的标点、空格和方框不得改写。
    for k in ("日期", "签署", "署名", "联系信息", "单位名称", "案号"):
        check(not any(re.search(r"[\u3000□▢☐]", s) for s in values.get(k, [])),
              k + "不得用全角空格或方框占位")
    check(not any(re.search(r"〔(?:申请人|日期|请求事项|署名|标题|法院)〕", s)
                  for s in expected), "尚有模板占位，请核对")
    check(not doc._element.xpath(".//w:pPr/*[self::w:keepNext or self::w:keepLines or self::w:pageBreakBefore "
                                 "or self::w:numPr or self::w:pStyle or self::w:outlineLvl or self::w:pBdr]"),
          "模板中出现分页控制、自动编号、段落样式或边框，请核对")
    return common["finish"](doc, expected)
