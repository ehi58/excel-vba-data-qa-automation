"""Draw README pictures of the workbook after a sample run, in an Excel-like frame.

Reads sample_output/DataQA_after_sample_run.xlsx (made by test_in_libreoffice.py --save-sample),
writes docs/*.png with headless Chrome.
"""
from __future__ import annotations

import html
import subprocess
import tempfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "sample_output" / "DataQA_after_sample_run.xlsx"
DOCS = ROOT / "docs"
TABS = ["Control", "Urgent", "Exceptions", "Freight", "AP_Invoices", "Imaging_Orders", "Changes", "Run_Log",
        "Rules", "Fields", "Feeds", "Lists", "Check_Types", "Test_Results"]

CSS = """
body { margin: 0; background: #ffffff; font-family: 'Segoe UI', 'Inter', Arial, sans-serif; }
.frame { display: inline-block; border: 1px solid #c8c8c8; }
.title { background: #217346; color: #fff; font-size: 13px; padding: 7px 12px; }
table { border-collapse: collapse; font-size: 12.5px; table-layout: fixed; }
td { box-sizing: border-box; border: 1px solid #e1e1e1; padding: 3px 6px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
     height: 19px; color: #1b1b1b; }
td.rh, td.ch { background: #f3f3f3; color: #555; text-align: center; font-size: 11.5px; border-color: #d4d4d4; }
td.num { text-align: right; }
.tabs { background: #f3f3f3; border-top: 1px solid #d4d4d4; font-size: 12px; padding: 0 6px; white-space: nowrap;
        overflow: hidden; }
.tab { display: inline-block; padding: 5px 11px; color: #444; }
.tab.on { background: #fff; color: #217346; font-weight: 600; border-bottom: 2px solid #217346; }
.buttons { padding: 10px 12px 12px; border-bottom: 1px solid #e1e1e1; }
.buttons .h { font-size: 19px; font-weight: 700; color: #1F3A5F; margin-bottom: 2px; }
.buttons .s { font-size: 12.5px; color: #666; margin-bottom: 10px; }
.btn { display: inline-block; width: 150px; text-align: center; padding: 6px 0; margin-right: 10px; font-size: 12.5px;
       background: linear-gradient(#fdfdfd, #e6e6e6); border: 1px solid #a8a8a8; border-radius: 3px; color: #111; }
"""


def color_of(cell) -> str | None:
    fill = cell.fill
    if fill is None or fill.fill_type != "solid":
        return None
    rgb = fill.fgColor.rgb if fill.fgColor is not None else None
    if not isinstance(rgb, str) or rgb in ("00000000", "FFFFFFFF"):
        return None
    return "#" + rgb[-6:]


HEADER_FILL = "#1F3A5F"


def font_color(cell) -> str | None:
    c = cell.font.color if cell.font else None
    rgb = c.rgb if c is not None and c.type == "rgb" else None
    if isinstance(rgb, str) and len(rgb) == 8 and rgb not in ("FF000000",):
        return "#" + rgb[-6:]
    # StyleHeader (modUtil.bas) sets white text on the navy header fill. LibreOffice
    # keeps the fill but drops that font color when it saves the sample, so draw the
    # header as Excel shows it.
    if (color_of(cell) or "").upper() == HEADER_FILL:
        return "#ffffff"
    return None


def sheet_html(ws, rows: range, cols: list[int], widths: dict[int, int], shorten=None) -> str:
    table_width = 34 + sum(widths.get(c, 90) for c in cols)
    out = [f'<table style="width:{table_width}px"><tr><td class="ch" style="width:34px"></td>']
    for c in cols:
        out.append(f'<td class="ch" style="width:{widths.get(c, 90)}px">{get_column_letter(c)}</td>')
    out.append("</tr>")
    for r in rows:
        out.append(f'<tr><td class="rh">{r}</td>')
        for c in cols:
            cell = ws.cell(r, c)
            value = cell.value
            if shorten:
                value = shorten(r, c, value)
            if hasattr(value, "strftime"):
                value = value.strftime("%Y-%m-%d" if (value.hour, value.minute) == (0, 0) else "%Y-%m-%d %H:%M")
            text = "" if value is None else str(value)
            style = []
            bg = color_of(cell)
            if bg:
                style.append(f"background:{bg}")
            fc = font_color(cell)
            if fc:
                style.append(f"color:{fc}")
            if cell.font and cell.font.bold:
                style.append("font-weight:600")
            if cell.font and cell.font.sz and cell.font.sz > 14:
                style.append(f"font-size:{cell.font.sz + 2}px")
            if cell.font and cell.font.i:
                style.append("font-style:italic")
            cls = ' class="num"' if isinstance(value, (int, float)) else ""
            later = [ws.cell(r, k).value for k in cols if k > c]
            if text and not cls and later and all(v in (None, "") for v in later[:6]):
                style.append("overflow:visible")  # text spills into empty cells, as in Excel
            out.append(f'<td{cls} style="{";".join(style)}">{html.escape(text)}</td>')
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


def page(title: str, active: str, body: str, width: int, top: str = "") -> str:
    tabs = "".join(f'<span class="tab{" on" if t == active else ""}">{t}</span>' for t in TABS)
    return (f"<html><head><meta charset='utf-8'><style>{CSS}</style></head><body>"
            f"<div class='frame'><div class='title'>{html.escape(title)}</div>"
            f"{top}{body}<div class='tabs'>{tabs}</div></div></body></html>")


BUTTONS = ("<div class='buttons'><div class='h'>Data QA Automation</div>"
           "<div class='s'>Checks every new file in the inbox against the Rules sheet, cleans what it safely can "
           "and puts what needs action today on the Urgent sheet.</div>"
           + "".join(f"<span class='btn'>{b}</span>" for b in
                     ["Run QA", "Run self-tests", "Email urgent list", "Reset demo"]) + "</div>")


def shoot(markup: str, out: Path, width: int, height: int) -> None:
    with tempfile.TemporaryDirectory() as tmp:
        page_path = Path(tmp) / "page.html"
        page_path.write_text(markup)
        raw = Path(tmp) / "shot.png"
        subprocess.run(["google-chrome", "--headless=new", "--no-sandbox", "--disable-gpu", "--hide-scrollbars",
                        f"--window-size={width + 120},{height}", f"--screenshot={raw}", page_path.as_uri()],
                       check=True, capture_output=True)
        img = Image.open(raw).convert("RGB")
        bg = Image.new("RGB", img.size, (255, 255, 255))
        box = ImageChops.difference(img, bg).getbbox()
        if box:
            img = img.crop((0, 0, min(img.width, box[2] + 8), min(img.height, box[3] + 8)))
        img.save(out)


def main() -> None:
    DOCS.mkdir(exist_ok=True)
    wb = load_workbook(SAMPLE)
    name = "DataQA_Automation.xlsm"

    ws = wb["Control"]
    widths = {1: 210, 2: 300, 3: 82, 4: 82, 5: 82, 6: 82, 7: 82, 8: 82, 9: 82, 10: 82, 11: 82}

    def control_short(r, c, v):
        if r == 24 and c == 2 and v:
            return "outbox/" + str(v).replace("\\", "/").split("/")[-1]
        return v

    body = sheet_html(ws, range(6, 32), list(range(1, 12)), widths, control_short)
    total = 34 + sum(widths.values()) + 2
    shoot(page(f"{name}  -  Control", "Control", body, total, BUTTONS), DOCS / "control_sheet.png", total + 20, 1000)

    ws = wb["Urgent"]
    widths = {1: 28, 2: 120, 3: 86, 4: 420, 5: 360, 6: 104, 7: 40, 8: 52, 9: 60}
    body = sheet_html(ws, range(1, 15), list(range(1, 10)), widths)
    total = 34 + sum(widths.values()) + 2
    shoot(page(f"{name}  -  Urgent", "Urgent", body, total), DOCS / "urgent_sheet.png", total + 20, 520)

    ws = wb["Freight"]
    cols = [1, 2, 3, 4, 7, 9, 10, 11, 12, 13, 14, 16, 17]
    widths = {1: 70, 2: 100, 3: 84, 4: 62, 7: 62, 9: 88, 10: 88, 11: 104, 12: 170, 13: 92, 14: 92, 16: 56, 17: 72}
    body = sheet_html(ws, range(1, 27), cols, widths)
    total = 34 + sum(widths.values()) + 2
    shoot(page(f"{name}  -  Freight (cleaned rows, problem cells highlighted)", "Freight", body, total),
          DOCS / "freight_sheet.png", total + 20, 820)

    ws = wb["Rules"]
    cols = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]
    widths = {1: 64, 2: 120, 3: 110, 4: 134, 5: 180, 6: 92, 7: 200, 8: 66, 9: 58, 10: 400}
    body = sheet_html(ws, range(1, 22), cols, widths)
    total = 34 + sum(widths.values()) + 2
    shoot(page(f"{name}  -  Rules (edit rules here, no code changes)", "Rules", body, total),
          DOCS / "rules_sheet.png", total + 20, 700)

    print("Wrote", ", ".join(p.name for p in sorted(DOCS.glob("*.png"))))


if __name__ == "__main__":
    main()
