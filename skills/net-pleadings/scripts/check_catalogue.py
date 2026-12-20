"""Check a draft catalogue against the selected Word template."""
import argparse
from pathlib import Path
from docx import Document


def check(catalogue, template):
    draft = Document(catalogue)
    model = Document(template)
    errors = []
    if len(draft.tables) != len(model.tables):
        errors.append("表格数量与模板不一致")
    for table, original in zip(draft.tables, model.tables):
        expected = [cell.text.strip() for cell in original.rows[0].cells]
        actual = [cell.text.strip() for cell in table.rows[0].cells]
        if actual != expected:
            errors.append("表头或栏序与模板不一致")
    return errors


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("catalogue", type=Path)
    parser.add_argument("template", type=Path)
    args = parser.parse_args()
    errors = check(args.catalogue, args.template)
    if errors:
        raise SystemExit("\n".join(errors))
