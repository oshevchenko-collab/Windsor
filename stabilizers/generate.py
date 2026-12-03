#!/usr/bin/env python3
"""Генерує таблиці результатів тестування стабілізаторів у різних форматах.

Єдине джерело даних — data.json (поруч із цим скриптом).
Щоб додати новий стабілізатор: допишіть рядки в "tests" у data.json
і запустіть:  python3 generate.py

Результат (папка output/):
  stabilizers.xlsx  — Excel: аркуші «Тести» і «Зведення» з формулами та списком статусів
  tests.csv         — CSV для Excel (UA): роздільник «;», десяткова кома, UTF-8 з BOM
  summary.csv       — зведення по кожному стабілізатору у тому ж форматі
  stabilizers.md    — Markdown (зручно читати на GitHub)
  stabilizers.pdf   — PDF для друку / архіву
"""
import csv
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent
OUT = HERE / "output"


def load():
    data = json.loads((HERE / "data.json").read_text(encoding="utf-8"))
    for t in data["tests"]:
        t["pout"] = round(t["ocp"] * t["vout_nom"], 2) if t.get("ocp") is not None else None
    return data


def summarize(tests):
    models = []
    for t in tests:
        if t["model"] not in models:
            models.append(t["model"])
    rows = []
    for m in models:
        mt = [t for t in tests if t["model"] == m]
        working = [t for t in mt if t["status"] == "Працює"]
        ocps = [t["ocp"] for t in working if t["ocp"] is not None]
        pouts = [t["pout"] for t in mt if t["pout"] is not None]
        rows.append({
            "model": m,
            "vin_min": min((t["vin"] for t in working), default=None),
            "ocp_min": min(ocps, default=None),
            "ocp_max": max(ocps, default=None),
            "pout_max": max(pouts, default=None),
            "points": len(mt),
        })
    return rows


TEST_HEAD = ["Стабілізатор", "Uвх, В", "Статус", "Захист (OCP), А",
             "Uвих ном., В", "Pвих при захисті, Вт", "Примітки"]
SUM_HEAD = ["Стабілізатор", "Мін. Uвх запуску, В", "Струм захисту мін., А",
            "Струм захисту макс., А", "Pвих макс., Вт", "Точок тесту"]


def test_row(t):
    return [t["model"], t["vin"], t["status"], t["ocp"], t["vout_nom"], t["pout"], t.get("notes") or ""]


def sum_row(s):
    return [s["model"], s["vin_min"], s["ocp_min"], s["ocp_max"], s["pout_max"], s["points"]]


def fmt_num(v):
    """Число для людини: десяткова кома, без зайвого ,0 у цілих."""
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        s = f"{v:.2f}".rstrip("0").rstrip(".")
        return s.replace(".", ",")
    return str(v)


# ---------- XLSX ----------
def write_xlsx(data, summary, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import CellIsRule

    wb = Workbook()
    ws = wb.active
    ws.title = "Тести"
    head_fill = PatternFill("solid", fgColor="F3F3F3")
    ws.append(TEST_HEAD)
    for i, t in enumerate(data["tests"], start=2):
        ws.append([t["model"], t["vin"], t["status"], t["ocp"], t["vout_nom"],
                   f'=IF(D{i}="","",D{i}*E{i})', t.get("notes") or None])
    last = 200  # формули та список статусів заздалегідь на рядки для нових тестів
    for i in range(len(data["tests"]) + 2, last + 1):
        ws[f"F{i}"] = f'=IF(D{i}="","",D{i}*E{i})'
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for col in "BDEF":
        for i in range(2, last + 1):
            ws[f"{col}{i}"].number_format = "0.0"
    for i in range(2, last + 1):
        ws[f"G{i}"].alignment = Alignment(wrap_text=True, vertical="top")
    dv = DataValidation(type="list", formula1='"' + ",".join(data["statuses"]) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"C2:C{last}")
    green = PatternFill("solid", fgColor="D9EAD3")
    red = PatternFill("solid", fgColor="F4CCCC")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for word, fill in (("Працює", green), ("Не працює", red), ("Нестабільно", yellow)):
        ws.conditional_formatting.add(f"C2:C{last}", CellIsRule(operator="equal", formula=[f'"{word}"'], fill=fill))
    for col, w in zip("ABCDEFG", (24, 10, 13, 13, 12, 15, 42)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    ss = wb.create_sheet("Зведення")
    ss.append(SUM_HEAD)
    rng = "Тести!$A$2:$A$1000"
    for i in range(2, 32):
        model = summary[i - 2]["model"] if i - 2 < len(summary) else None
        ss[f"A{i}"] = model
        ss[f"B{i}"] = f'=IF(A{i}="","",_xlfn.MINIFS(Тести!$B$2:$B$1000,{rng},A{i},Тести!$C$2:$C$1000,"Працює"))'
        ss[f"C{i}"] = f'=IF(A{i}="","",_xlfn.MINIFS(Тести!$D$2:$D$1000,{rng},A{i},Тести!$C$2:$C$1000,"Працює"))'
        ss[f"D{i}"] = f'=IF(A{i}="","",_xlfn.MAXIFS(Тести!$D$2:$D$1000,{rng},A{i}))'
        ss[f"E{i}"] = f'=IF(A{i}="","",_xlfn.MAXIFS(Тести!$F$2:$F$1000,{rng},A{i}))'
        ss[f"F{i}"] = f'=IF(A{i}="","",COUNTIF({rng},A{i}))'
        for col in "BCDE":
            ss[f"{col}{i}"].number_format = "0.0"
    for c in ss[1]:
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for col, w in zip("ABCDEF", (24, 14, 14, 14, 12, 10)):
        ss.column_dimensions[col].width = w
    ss.freeze_panes = "A2"
    wb.save(path)


# ---------- CSV ----------
def write_csv(path, head, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(head)
        for r in rows:
            w.writerow([fmt_num(v) if isinstance(v, (int, float)) else ("" if v is None else v) for v in r])


# ---------- Markdown ----------
def md_table(head, rows):
    esc = lambda v: (fmt_num(v) if isinstance(v, (int, float)) else ("—" if v in (None, "") else str(v))).replace("|", "\\|")
    lines = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    lines += ["| " + " | ".join(esc(v) if v not in (None, "") else "—" for v in r) + " |" for r in rows]
    return "\n".join(lines)


def write_md(data, summary, path):
    tests_rows = [test_row(t) for t in data["tests"]]
    text = (
        f"# {data['title']}\n\n"
        "Pвих при захисті = Uвих ном. × струм захисту (оцінка; при спрацюванні захисту "
        "вихідна напруга може просідати).\n\n"
        "## Зведення\n\n" + md_table(SUM_HEAD, [sum_row(s) for s in summary]) + "\n\n"
        "## Результати тестів\n\n" + md_table(TEST_HEAD, tests_rows) + "\n"
    )
    path.write_text(text, encoding="utf-8")


# ---------- PDF ----------
def write_pdf(data, summary, path):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    pdfmetrics.registerFont(TTFont("DejaVu", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"))
    pdfmetrics.registerFont(TTFont("DejaVu-Bold", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"))
    body = ParagraphStyle("b", fontName="DejaVu", fontSize=8.5, leading=11)
    bold = ParagraphStyle("h", parent=body, fontName="DejaVu-Bold")
    h1 = ParagraphStyle("h1", fontName="DejaVu-Bold", fontSize=15, leading=19, spaceAfter=4)
    h2 = ParagraphStyle("h2", fontName="DejaVu-Bold", fontSize=11, leading=14, spaceBefore=8, spaceAfter=4)
    status_bg = {"Працює": "#D9EAD3", "Не працює": "#F4CCCC", "Нестабільно": "#FFF2CC"}

    def table(head, rows, widths, status_col=None):
        cell = lambda v: Paragraph(fmt_num(v) if isinstance(v, (int, float)) else ("—" if v in (None, "") else str(v)), body)
        t = Table([[Paragraph(h, bold) for h in head]] + [[cell(v) for v in r] for r in rows],
                  colWidths=[w * mm for w in widths], repeatRows=1, hAlign="LEFT")
        style = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F3F3F3")),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#BBBBBB")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ]
        if status_col is not None:
            for i, r in enumerate(rows, start=1):
                if r[status_col] in status_bg:
                    style.append(("BACKGROUND", (status_col, i), (status_col, i), colors.HexColor(status_bg[r[status_col]])))
        t.setStyle(TableStyle(style))
        return t

    doc = SimpleDocTemplate(str(path), pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm,
                            topMargin=12 * mm, bottomMargin=12 * mm, title=data["title"])
    story = [
        Paragraph(data["title"], h1),
        Paragraph("Pвих при захисті = Uвих ном. × струм захисту (оцінка).", body),
        Paragraph("Зведення", h2),
        table(SUM_HEAD, [sum_row(s) for s in summary], (70, 38, 38, 38, 32, 28)),
        Paragraph("Результати тестів", h2),
        table(TEST_HEAD, [test_row(t) for t in data["tests"]], (55, 20, 28, 30, 26, 32, 82), status_col=2),
    ]
    doc.build(story)


def main():
    data = load()
    summary = summarize(data["tests"])
    OUT.mkdir(exist_ok=True)
    write_xlsx(data, summary, OUT / "stabilizers.xlsx")
    write_csv(OUT / "tests.csv", TEST_HEAD, [test_row(t) for t in data["tests"]])
    write_csv(OUT / "summary.csv", SUM_HEAD, [sum_row(s) for s in summary])
    write_md(data, summary, OUT / "stabilizers.md")
    write_pdf(data, summary, OUT / "stabilizers.pdf")
    for p in sorted(OUT.iterdir()):
        print(p.relative_to(HERE))


if __name__ == "__main__":
    main()
