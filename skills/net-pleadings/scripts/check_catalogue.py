"""Check a draft catalogue against the selected Word template."""
import argparse
import re
from pathlib import Path
from docx import Document


def check_header(draft, model):
    """仅检查通用模板的日期行，不替换法院表样或律师定稿中的字段。"""
    if not any(p.text.strip() == "提交日期：" for p in model.paragraphs):
        return []
    rows = [p for p in draft.paragraphs if re.match(r"^\s*提交日期[：:]", p.text)]
    if len(rows) != 1:
        return ["请保留模板中的一行提交日期"]
    row = rows[0]
    value = re.split("[：:]", row.text, maxsplit=1)[1]
    if row._p.xpath(".//w:fldSimple|.//w:fldChar|.//w:instrText|.//w:sym|.//w:drawing|.//w:pict"):
        return ["提交日期不得包含自动域、符号控件或图形"]
    if not value:
        return []
    # 全角空格在显示编辑标记时会呈现空心方框，不能先 strip() 再检查。
    if "\u3000" in value or not re.fullmatch(
            r" *(?:[0-9０-９〇零一二三四五六七八九○]{4} *年 *[0-9０-９〇零一二三四五六七八九十]{1,3} *月 *"
            r"[0-9０-９〇零一二三四五六七八九十]{1,3} *日|\d{4}[-./]\d{1,2}[-./]\d{1,2}) *", value):
        return ["提交日期未确定时只留“提交日期：”，已确定时填写实际日期，删除占位和全角空格"]
    return []


def check(catalogue, template):
    draft = Document(catalogue)
    model = Document(template)
    errors = check_header(draft, model)
    if len(draft.tables) != len(model.tables):
        errors.append("表格数量与模板不一致")
    for table, original in zip(draft.tables, model.tables):
        expected = [cell.text.strip() for cell in original.rows[0].cells]
        actual = [cell.text.strip() for cell in table.rows[0].cells]
        if actual != expected:
            errors.append("表头或栏序与模板不一致")
        if "证据名称" in expected:
            index = expected.index("证据名称")
            for row in table.rows[1:]:
                if len(row.cells) > index and row.cells[index].text.strip().startswith("同上"):
                    errors.append("存在以同上代替证据名称的拆行，请按提交原件核对")
                    break
    return errors


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("catalogue", type=Path)
    parser.add_argument("template", type=Path)
    args = parser.parse_args()
    errors = check(args.catalogue, args.template)
    if errors:
        raise SystemExit("\n".join(errors))
