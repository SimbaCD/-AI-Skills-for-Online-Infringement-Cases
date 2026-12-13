"""Draw an editable case timeline from a UTF-8 JSON file (standard library only)."""
import argparse
import json
import textwrap
from pathlib import Path
from xml.sax.saxutils import escape

COLORS = ("#24528c", "#966017", "#804068", "#207568", "#584c89")


def label(x, y, value, size, color="#203346", weight=400):
    return (f'<text x="{x}" y="{y}" font-size="{size}" fill="{color}" '
            f'font-weight="{weight}">{escape(value)}</text>')


def marker(index, x, y):
    color = COLORS[index]
    if index == 0:
        return f'<circle cx="{x}" cy="{y}" r="7" fill="{color}"/>'
    if index == 1:
        return f'<rect x="{x-6}" y="{y-6}" width="12" height="12" fill="{color}"/>'
    if index == 2:
        return f'<path d="M{x} {y-8}l8 8 -8 8 -8 -8z" fill="{color}"/>'
    if index == 4:
        return f'<circle cx="{x}" cy="{y}" r="6" fill="white" stroke="{color}" stroke-width="3"/>'
    return f'<path d="M{x} {y-8}l8 14h-16z" fill="{color}"/>'


def render(data):
    title = data["title"].strip()
    events = data["events"]
    if not title or len(title) > 28 or not events:
        raise ValueError("Supply a short title and at least one event")
    categories = list(dict.fromkeys(e["type"] for e in events))
    if len(categories) > len(COLORS):
        raise ValueError("Group events into at most five categories or split the figure")
    parts = [label(36, 58, title, 30, weight=600)]
    y = 118
    nodes = []
    for e in events:
        fields = [e[k].strip() for k in ("when", "type", "actor", "event")]
        when, kind, actor, event = fields
        if not all(fields) or len(when) > 16 or len(kind) > 6 or len(actor) > 12:
            raise ValueError("Use a concise date, category and actor")
        index = categories.index(e["type"])
        color = COLORS[index]
        symbol = marker(index, 235, y)
        nodes.append(y)
        lines = textwrap.wrap(event, width=24)
        if len(lines) > 2:
            raise ValueError("Shorten the event to one action")
        parts.extend([symbol, label(36, y+6, when, 17),
                      label(260, y+5, kind, 16, color, 600),
                      label(380, y+5, actor, 16, "#526576")])
        for line_no, line in enumerate(lines):
            parts.append(label(380, y+34+27*line_no, line, 20))
        y += 83 + 27*(len(lines)-1)
    height = y-18
    axis = f'<path d="M235 {nodes[0]}V{nodes[-1]}" stroke="#99a8b3" stroke-width="2"/>' if nodes else ""
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="920" height="{height}" '
            f'viewBox="0 0 920 {height}" role="img" font-family="Microsoft YaHei, Noto Sans CJK SC, sans-serif">'
            f'<title>{escape(title)}</title><rect width="100%" height="100%" fill="white"/>'
            + axis + "".join(parts) + "</svg>")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    svg = render(json.loads(args.input.read_text(encoding="utf-8-sig")))
    with args.output.open("x", encoding="utf-8") as target:
        target.write(svg)
