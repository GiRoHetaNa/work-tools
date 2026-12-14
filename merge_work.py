#!/usr/bin/env python3
"""庫存＋工廠排程整合工具（標準函式庫版）。

讀 work 工作區域最新一份「<日期>-庫存表整理.xlsx」與
「工廠排程-<日期>整理.xlsx」，產出「工作整理-<日期>.xlsx」三張表：
摘要（能出貨為負的料號，同料號跨倉合併，對照排程總量與預估補足日）、
庫存表、工廠排程。只輸出 JSON 摘要，模型不必讀整張表。

注意：摘要跨倉合併只是參考；排程數量多半是指定客戶的，
不等於能自由出貨。分開的庫存整理與排程整理檔照舊保留，本程式不刪檔。

用法：
  merge_work.py --archive-dir work [--date YYYY-MM-DD]
                [--inventory 檔] [--schedule 檔]
"""
import argparse
import json
import re
import sys
import zipfile
from collections import defaultdict
from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape

sys.path.insert(0, str(Path(__file__).resolve().parent))
from inventory_organize import read_xlsx

SUMMARY_HEADERS = ["料號", "品名", "庫存合計", "通知出貨合計", "能出貨數量",
                   "缺口", "工廠排程總量", "預估補足日", "備註"]
SUMMARY_WIDTHS = [11, 52, 11, 13, 12, 9, 13, 12, 18]
INV_WIDTHS = [9.55, 54.89, 8.33, 6.11, 9.11, 11.66]
SCH_WIDTHS = [12, 11, 16, 52, 9, 18, 11, 10, 10]


def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def sheet_xml(headers, rows, widths, numeric_from, formula_col=-1):
    def cell(ref, value, style=0, formula=None):
        s = f' s="{style}"' if style else ""
        if formula is not None:
            return f'<c r="{ref}"{s}><f>{formula}</f><v>{value}</v></c>'
        if value is None or value == "":
            return f'<c r="{ref}"{s}/>'
        if isinstance(value, (int, float)):
            return f'<c r="{ref}"{s}><v>{value}</v></c>'
        return (f'<c r="{ref}"{s} t="inlineStr"><is>'
                f'<t>{escape(str(value))}</t></is></c>')

    cols = "".join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>'
                   for i, w in enumerate(widths))
    out = ['<row r="1">' + "".join(
        cell(f"{col_letter(i)}1", h) for i, h in enumerate(headers)) + "</row>"]
    for r, row in enumerate(rows, 2):
        cells = []
        for i, v in enumerate(row):
            style = 1 if i >= numeric_from and isinstance(v, (int, float)) else 0
            if i == formula_col:
                cells.append(cell(f"{col_letter(i)}{r}", v, style,
                                  formula=f"D{r}-E{r}"))
            else:
                cells.append(cell(f"{col_letter(i)}{r}", v, style))
        out.append(f'<row r="{r}">' + "".join(cells) + "</row>")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/'
            'spreadsheetml/2006/main">'
            f"<cols>{cols}</cols><sheetData>{''.join(out)}</sheetData>"
            "</worksheet>")


def write_multi_xlsx(path, sheets):
    """sheets: [(名稱, headers, rows, widths, numeric_from, formula_col)]"""
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main">'
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts>'
        '<fonts count="1"><font><sz val="10"/><name val="Arial"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" '
        'borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" '
        'applyFont="1"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" '
        'applyNumberFormat="1" applyFont="1"/></cellXfs></styleSheet>')
    sheet_tags = "".join(
        f'<sheet name="{escape(name)}" sheetId="{i+1}" r:id="rId{i+1}"/>'
        for i, (name, *_rest) in enumerate(sheets))
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
        '2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/'
        f'2006/relationships"><sheets>{sheet_tags}</sheets></workbook>')
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType='
        '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
        'worksheet+xml"/>' for i in range(len(sheets)))
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
        'content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-'
        'package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.'
        'openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        f"{overrides}"
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.'
        'openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>')
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
        'relationships"><Relationship Id="rId1" Type="http://schemas.'
        'openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/></Relationships>')
    wb_rels_items = "".join(
        f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{i+1}.xml"/>' for i in range(len(sheets)))
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
        f'relationships">{wb_rels_items}'
        f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.'
        'openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/></Relationships>')
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        for i, (_name, headers, rows, widths, numeric_from, formula_col) \
                in enumerate(sheets):
            z.writestr(f"xl/worksheets/sheet{i+1}.xml",
                       sheet_xml(headers, rows, widths, numeric_from,
                                 formula_col))
        z.writestr("xl/styles.xml", styles)


def latest(archive, pattern):
    """依檔名日期取最新，取不到日期的排最後以修改時間比。"""
    def key(p):
        m = re.search(r"(\d{4}-\d{2}-\d{2})", p.name)
        return (m.group(1) if m else "", p.stat().st_mtime)
    candidates = sorted(archive.glob(pattern), key=key)
    return candidates[-1] if candidates else None


def norm_code(value):
    if isinstance(value, (int, float)):
        return f"{int(value):08d}"
    return str(value).strip() if value is not None else ""


def main():
    ap = argparse.ArgumentParser(description="庫存＋工廠排程整合")
    ap.add_argument("--archive-dir", required=True, help="work 工作區域")
    ap.add_argument("--date", help="整合檔日期 YYYY-MM-DD（預設取庫存檔日期）")
    ap.add_argument("--inventory", help="庫存整理檔（預設 archive 內最新）")
    ap.add_argument("--schedule", help="工廠排程整理檔（預設 archive 內最新）")
    args = ap.parse_args()
    archive = Path(args.archive_dir)

    inv_path = Path(args.inventory) if args.inventory else \
        latest(archive, "*-庫存表整理.xlsx")
    sch_path = Path(args.schedule) if args.schedule else \
        latest(archive, "工廠排程-*整理.xlsx")
    for label, p in [("庫存整理檔", inv_path), ("工廠排程整理檔", sch_path)]:
        if not p or not p.exists():
            print(json.dumps({"ok": False, "error": f"找不到{label}：{p}"},
                             ensure_ascii=False))
            return 1

    inv_rows = read_xlsx(inv_path)
    sch_rows = read_xlsx(sch_path)
    if len(inv_rows) < 2 or len(sch_rows) < 1:
        print(json.dumps({"ok": False, "error": "輸入檔沒有資料列"},
                         ensure_ascii=False))
        return 1
    inv_headers = [str(h).strip() if h is not None else "" for h in inv_rows[0]]
    sch_headers = [str(h).strip() if h is not None else "" for h in sch_rows[0]]
    for need in ["編號", "品名", "庫存", "通知出貨"]:
        if need not in inv_headers:
            print(json.dumps({"ok": False,
                              "error": f"庫存檔缺欄位 {need}：{inv_headers}"},
                             ensure_ascii=False))
            return 1
    for need in ["包裝日期", "料號", "數量"]:
        if need not in sch_headers:
            print(json.dumps({"ok": False,
                              "error": f"排程檔缺欄位 {need}：{sch_headers}"},
                             ensure_ascii=False))
            return 1

    inv_data = []
    agg = {}
    for row in inv_rows[1:]:
        row = list(row) + [None] * (len(inv_headers) - len(row))
        code = norm_code(row[inv_headers.index("編號")])
        if not code.isdigit():
            continue
        stock = int(row[inv_headers.index("庫存")] or 0)
        notify = int(row[inv_headers.index("通知出貨")] or 0)
        row[0] = code
        if len(row) > 5:
            row[5] = stock - notify
        inv_data.append(row[:len(inv_headers)])
        a = agg.setdefault(code, {"品名": row[inv_headers.index("品名")],
                                  "庫存": 0, "通知出貨": 0})
        a["庫存"] += stock
        a["通知出貨"] += notify

    sch_data = []
    schedule = defaultdict(list)
    d_i, c_i, q_i = (sch_headers.index("包裝日期"),
                     sch_headers.index("料號"), sch_headers.index("數量"))
    for row in sch_rows[1:]:
        row = list(row) + [None] * (len(sch_headers) - len(row))
        code = norm_code(row[c_i])
        if not code.isdigit():
            continue
        row[c_i] = code
        sch_data.append(row[:len(sch_headers)])
        schedule[code].append((str(row[d_i]), int(row[q_i] or 0)))
    for batches in schedule.values():
        batches.sort()

    summary_rows = []
    for code, a in agg.items():
        available = a["庫存"] - a["通知出貨"]
        if available >= 0:
            continue
        shortage = -available
        batches = schedule.get(code, [])
        total = sum(q for _d, q in batches)
        cover_date, cumulative = "", 0
        for d, q in batches:
            cumulative += q
            if cumulative >= shortage:
                cover_date = d
                break
        if not batches:
            note = "排程上沒有"
        elif not cover_date:
            note = f"排程不足，還差 {shortage - total}"
        else:
            note = ""
        summary_rows.append([code, a["品名"], a["庫存"], a["通知出貨"],
                             available, shortage, total, cover_date, note])
    summary_rows.sort(key=lambda r: r[4])

    date_str = args.date
    if not date_str:
        m = re.search(r"(\d{4}-\d{2}-\d{2})", inv_path.name)
        date_str = m.group(1) if m else date.today().isoformat()
    out_path = archive / f"工作整理-{date_str}.xlsx"
    write_multi_xlsx(out_path, [
        ("摘要", SUMMARY_HEADERS, summary_rows, SUMMARY_WIDTHS, 2, -1),
        ("庫存表", inv_headers, inv_data, INV_WIDTHS, 3, 5),
        ("工廠排程", sch_headers, sch_data, SCH_WIDTHS, 4, -1),
    ])

    print(json.dumps({
        "ok": True,
        "output": str(out_path),
        "date": date_str,
        "inventory_input": str(inv_path),
        "schedule_input": str(sch_path),
        "inventory_rows": len(inv_data),
        "schedule_rows": len(sch_data),
        "negative_codes": len(summary_rows),
        "no_schedule": [r[0] for r in summary_rows if r[6] == 0],
        "shortages": [
            {"料號": r[0], "品名": r[1], "能出貨數量": r[4],
             "工廠排程總量": r[6], "預估補足日": r[7] or None, "備註": r[8]}
            for r in summary_rows[:5]],
        "caveat": "摘要同料號跨倉合併；排程多半指定客戶，僅供參考",
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
