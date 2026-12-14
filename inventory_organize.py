#!/usr/bin/env python3
"""庫存表整理工具（標準函式庫版，不需 openpyxl）。

把原始匯出庫存表整理成固定格式：
保留 編號/品名/倉/儲/批/庫存/通知出貨，新增 能出貨數量（=庫存-通知出貨），
刪去其他欄與表尾合計/系統列，驗證合計後歸檔。
只輸出 JSON 摘要，讓呼叫的模型不必讀整張表，減少流量。

用法：
  inventory_organize.py <原始檔.xlsx> [--archive-dir DIR] [--date YYYY-MM-DD]
                        [--mapping 料號型號對照表.csv]
  inventory_organize.py --archive-dir DIR   # 自動找 DIR/inbox 最新 xlsx
"""
import argparse
import csv
import json
import os
import re
import sys
import zipfile
from datetime import date
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
KEEP = ["編號", "品名", "倉/儲/批", "庫存", "通知出貨"]
OUT_HEADERS = KEEP + ["能出貨數量"]
WIDTHS = [9.55, 54.89, 8.33, 6.11, 9.11, 11.66]


def col_index(ref):
    letters = re.match(r"([A-Z]+)", ref).group(1)
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _parse_sheet(root, shared):
    rows = []
    for row_el in root.iter(f"{{{NS['m']}}}row"):
        cells = {}
        max_c = -1
        for c in row_el.findall("m:c", NS):
            idx = col_index(c.get("r"))
            max_c = max(max_c, idx)
            t = c.get("t")
            v_el = c.find("m:v", NS)
            is_el = c.find("m:is", NS)
            if t == "inlineStr" and is_el is not None:
                value = "".join(x.text or "" for x in is_el.iter(f"{{{NS['m']}}}t"))
            elif v_el is None or v_el.text is None:
                value = None
            elif t == "s":
                value = shared[int(v_el.text)]
            elif t == "str":
                value = v_el.text
            else:
                try:
                    value = float(v_el.text)
                    if value == int(value):
                        value = int(value)
                except ValueError:
                    value = v_el.text
            cells[idx] = value
        rows.append([cells.get(i) for i in range(max_c + 1)])
    return rows


def read_xlsx_sheets(path):
    """回傳 {工作表名: rows}。"""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        targets = {rel.get("Id"): rel.get("Target") for rel in rels}
        sheets = {}
        for sheet_el in wb.findall("m:sheets/m:sheet", NS):
            name = sheet_el.get("name")
            target = targets.get(sheet_el.get(f"{{{NS['r']}}}id"),
                                 "worksheets/sheet1.xml")
            sheet_path = target if target.startswith("xl/") else "xl/" + target.lstrip("/")
            sheets[name] = _parse_sheet(ET.fromstring(z.read(sheet_path)), shared)
        return sheets


def read_xlsx(path):
    """回傳第一張工作表的 rows。"""
    return next(iter(read_xlsx_sheets(path).values()))


def write_xlsx(path, headers, rows, widths=None, formula_col=5, numeric_from=3):
    """寫出最小可用 xlsx：Arial 10、數字 #,##0、F 欄公式附快取值。"""
    def cell(ref, value, style=0, formula=None):
        s = f' s="{style}"' if style else ""
        if formula is not None:
            return f'<c r="{ref}"{s}><f>{formula}</f><v>{value}</v></c>'
        if value is None:
            return f'<c r="{ref}"{s}/>'
        if isinstance(value, (int, float)):
            return f'<c r="{ref}"{s}><v>{value}</v></c>'
        return f'<c r="{ref}"{s} t="inlineStr"><is><t>{escape(str(value))}</t></is></c>'

    def col_letter(i):
        s = ""
        i += 1
        while i:
            i, r = divmod(i - 1, 26)
            s = chr(65 + r) + s
        return s

    cols = "".join(
        f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(widths or WIDTHS))
    sheet_rows = []
    sheet_rows.append('<row r="1">' + "".join(
        cell(f"{col_letter(i)}1", h) for i, h in enumerate(headers)) + "</row>")
    for r, row in enumerate(rows, 2):
        cells = []
        for i, v in enumerate(row):
            style = 1 if i >= numeric_from and isinstance(v, (int, float)) else 0
            if i == formula_col:
                cells.append(cell(f"F{r}", v, style, formula=f"D{r}-E{r}"))
            else:
                cells.append(cell(f"{col_letter(i)}{r}", v, style))
        sheet_rows.append(f'<row r="{r}">' + "".join(cells) + "</row>")
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<cols>{cols}</cols><sheetData>{''.join(sheet_rows)}</sheetData></worksheet>")
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts>'
        '<fonts count="1"><font><sz val="10"/><name val="Arial"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" '
        'applyNumberFormat="1" applyFont="1"/></cellXfs></styleSheet>')
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>")
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>")
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>")
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet)
        z.writestr("xl/styles.xml", styles)


def extract_model(name):
    m = re.search(r"\b([A-Z]{2,}[A-Z0-9]*\d+[A-Z0-9]*-[0-9]+[A-Z]*)\b", name or "")
    if m:
        return m.group(1)
    m = re.search(r"(?:電池\s+)([A-Za-z0-9][A-Za-z0-9\- ]*?)(?:\(|（|$)", name or "")
    return m.group(1).strip() if m else ""


def update_mapping(mapping_path, data_rows):
    """把新料號補進對照表，回傳新增料號清單。"""
    existing = {}
    if mapping_path and Path(mapping_path).exists():
        with open(mapping_path, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                existing[r["料號"]] = r
    added = []
    for code, name, *_ in data_rows:
        if code not in existing:
            existing[code] = {"料號": code, "型號": extract_model(name), "品名": name}
            added.append(code)
    if mapping_path and added:
        rows = [existing[k] for k in sorted(existing)]
        with open(mapping_path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["料號", "型號", "品名"])
            w.writeheader()
            w.writerows(rows)
    return added, len(existing)


def main():
    ap = argparse.ArgumentParser(description="庫存表整理歸檔")
    ap.add_argument("input", nargs="?", help="原始庫存表 xlsx")
    ap.add_argument("--archive-dir", help="歸檔資料夾（寫入 庫存表.xlsx 與日期版）")
    ap.add_argument("--date", help="日期版檔名日期 YYYY-MM-DD（預設取檔名或今天）")
    ap.add_argument("--mapping", help="料號型號對照表 csv（自動補新料號）")
    ap.add_argument("--output", help="直接指定輸出檔（不歸檔時用）")
    args = ap.parse_args()

    input_path = args.input
    if not input_path:
        if not args.archive_dir:
            ap.error("需要原始檔路徑，或 --archive-dir 讓工具找 inbox")
        inbox = Path(args.archive_dir) / "inbox"
        candidates = sorted(inbox.glob("*.xlsx"), key=lambda p: p.stat().st_mtime)
        if not candidates:
            print(json.dumps({"ok": False, "error": f"inbox 裡沒有 xlsx：{inbox}"},
                             ensure_ascii=False))
            return 1
        input_path = str(candidates[-1])

    rows = read_xlsx(input_path)
    if not rows:
        print(json.dumps({"ok": False, "error": "檔案是空的"}, ensure_ascii=False))
        return 1
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    idx = {}
    for name in KEEP:
        if name not in header:
            print(json.dumps({"ok": False, "error": f"缺欄位：{name}，表頭是 {header}"},
                             ensure_ascii=False))
            return 1
        idx[name] = header.index(name)

    data = []
    footer = None
    for row in rows[1:]:
        def get(name):
            i = idx[name]
            return row[i] if i < len(row) else None
        code = get("編號")
        if isinstance(code, str) and code.replace(" ", "").startswith("合計"):
            footer = row
            continue
        if isinstance(code, (int, float)):
            code = f"{int(code):08d}"
        if not isinstance(code, str) or not code.strip().isdigit():
            continue  # 系統列/空白列
        stock, notify = get("庫存"), get("通知出貨")
        if not isinstance(stock, (int, float)) or not isinstance(notify, (int, float)):
            print(json.dumps({"ok": False,
                              "error": f"料號 {code} 庫存/通知出貨不是數字：{stock}/{notify}"},
                             ensure_ascii=False))
            return 1
        data.append([code.strip(), get("品名"), get("倉/儲/批"),
                     int(stock), int(notify), int(stock) - int(notify)])

    if not data:
        print(json.dumps({"ok": False, "error": "沒有資料列"}, ensure_ascii=False))
        return 1

    stock_total = sum(r[3] for r in data)
    notify_total = sum(r[4] for r in data)
    warnings = []
    if footer is not None and len(footer) > 4:
        # 原始表尾合計列欄位錯位：B=庫存合計、E=通知出貨合計
        if isinstance(footer[1], (int, float)) and int(footer[1]) != stock_total:
            warnings.append(f"庫存合計與表尾不符：整理後 {stock_total}，表尾 {int(footer[1])}")
        if isinstance(footer[4], (int, float)) and int(footer[4]) != notify_total:
            warnings.append(f"通知出貨合計與表尾不符：整理後 {notify_total}，表尾 {int(footer[4])}")
    if warnings:
        print(json.dumps({"ok": False, "error": "；".join(warnings),
                          "rows": len(data)}, ensure_ascii=False))
        return 1

    date_str = args.date
    if not date_str:
        m = re.search(r"(\d{4}-\d{2}-\d{2})", Path(input_path).name)
        date_str = m.group(1) if m else date.today().isoformat()

    outputs = []
    if args.output:
        write_xlsx(args.output, OUT_HEADERS, data)
        outputs.append(args.output)
    if args.archive_dir:
        archive = Path(args.archive_dir)
        for name in [f"{date_str}-庫存表整理.xlsx"]:
            out = archive / name
            write_xlsx(out, OUT_HEADERS, data)
            outputs.append(str(out))
    if not outputs:
        out = str(Path(input_path).with_name(f"{date_str}-庫存表整理.xlsx"))
        write_xlsx(out, OUT_HEADERS, data)
        outputs.append(out)

    mapping_path = args.mapping
    if not mapping_path and args.archive_dir:
        candidate = Path(args.archive_dir) / "料號型號對照表.csv"
        mapping_path = str(candidate) if candidate.exists() else None
    added, mapping_total = update_mapping(mapping_path, data) if mapping_path else ([], None)

    negatives = sorted((r for r in data if r[5] < 0), key=lambda r: r[5])
    summary = {
        "ok": True,
        "input": input_path,
        "outputs": outputs,
        "date": date_str,
        "rows": len(data),
        "codes": len({r[0] for r in data}),
        "stock_total": stock_total,
        "notify_total": notify_total,
        "available_total": stock_total - notify_total,
        "negative_rows": len(negatives),
        "top_shortages": [
            {"料號": r[0], "品名": r[1], "倉/儲/批": r[2],
             "庫存": r[3], "通知出貨": r[4], "能出貨數量": r[5]}
            for r in negatives[:5]],
        "new_codes_added": added,
        "mapping_total": mapping_total,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
