#!/usr/bin/env python3
"""出貨表產生工具（標準函式庫版）。

輸入結構化 JSON，產生固定版式的出貨表 xlsx：
第 1 列標題（粗體 13）、第 2 列品項資訊、第 4 列欄位表頭（粗體置中）、
資料列、最後一列合計。欄位：區域/配送地點/地址/聯絡人/電話/地址碼/
數量/訂單號碼/備註。
若環境有 LibreOffice（soffice），產生後自動重新匯出成標準包裝，
避免 Excel 開檔跳復原警告；沒有 soffice 時照常產出並在摘要註明。
產出後會讀回驗證合計與筆數。

輸入 JSON 格式：
  {
    "出貨日": "2026-12-22",
    "型號": "FTN100-12IFR",
    "料號": "03750001",
    "客戶": "台灣大哥大（經盈正豫順）",
    "客戶簡稱": "台哥大",
    "總數量": 500,
    "明細": [
      {"區域": "北一", "配送地點": "捷航汐止倉", "地址": "...",
       "聯絡人": "張晉榮", "電話": "0958-903793", "地址碼": "0326",
       "數量": 100, "訂單號碼": "IFE-26120101", "備註": "..."}
    ]
  }
「標題」「工作表」可省略，程式會由客戶簡稱/型號/出貨日組出。

用法：
  ship_table.py input.json --output 出貨表.xlsx
  ship_table.py --json '{...}' --output 出貨表.xlsx
  cat input.json | ship_table.py - --output 出貨表.xlsx
"""
import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

sys.path.insert(0, str(Path(__file__).resolve().parent))
from inventory_organize import read_xlsx

HEADERS = ["區域", "配送地點", "地址", "聯絡人", "電話", "地址碼",
           "數量", "訂單號碼", "備註"]
WIDTHS = [8, 20, 38, 10, 14, 10, 8, 16, 42]
QTY_COL = 6  # 數量欄 index（0-based）


def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def write_table_xlsx(path, sheet_name, title, info, rows, total):
    """rows: 已轉成 HEADERS 順序的資料列（list of list）。"""
    def cell(ref, value, style=0):
        s = f' s="{style}"' if style else ""
        if value is None or value == "":
            return f'<c r="{ref}"{s}/>'
        if isinstance(value, (int, float)):
            return f'<c r="{ref}"{s}><v>{value}</v></c>'
        return (f'<c r="{ref}"{s} t="inlineStr"><is><t>{escape(str(value))}'
                f"</t></is></c>")

    sheet_rows = []
    sheet_rows.append('<row r="1">' + cell("A1", title, 2) + "</row>")
    sheet_rows.append('<row r="2">' + cell("A2", info, 0) + "</row>")
    sheet_rows.append('<row r="4">' + "".join(
        cell(f"{col_letter(i)}4", h, 3) for i, h in enumerate(HEADERS)) + "</row>")
    for n, row in enumerate(rows, 5):
        sheet_rows.append(f'<row r="{n}">' + "".join(
            cell(f"{col_letter(i)}{n}", v, 0) for i, v in enumerate(row)) + "</row>")
    total_row = len(rows) + 5
    sheet_rows.append(f'<row r="{total_row}">'
                      + cell(f"F{total_row}", "合計", 1)
                      + cell(f"G{total_row}", total, 1) + "</row>")
    cols = "".join(
        f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(WIDTHS))
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<cols>{cols}</cols><sheetData>{''.join(sheet_rows)}</sheetData></worksheet>")
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="3">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="13"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" '
        'applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf>'
        "</cellXfs></styleSheet>")
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets></workbook>')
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


def libreoffice_reexport(path):
    """用 LibreOffice 重新匯出成標準包裝；成功回 True。"""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False
    path = Path(path)
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run([soffice, "--headless", "--convert-to", "xlsx",
                            "--outdir", td, str(path)],
                           capture_output=True, timeout=120)
        converted = Path(td) / path.name
        if r.returncode == 0 and converted.exists():
            shutil.copyfile(converted, path)
            return True
    return False


def fail(msg, **extra):
    print(json.dumps({"ok": False, "error": msg, **extra},
                     ensure_ascii=False, indent=2))
    return 1


def main():
    ap = argparse.ArgumentParser(description="出貨表產生")
    ap.add_argument("input", nargs="?", help="輸入 JSON 檔（- 表示 stdin）")
    ap.add_argument("--json", help="直接給 JSON 字串")
    ap.add_argument("--output", required=True, help="輸出 xlsx 路徑")
    ap.add_argument("--no-libreoffice", action="store_true",
                    help="不做 LibreOffice 重新匯出")
    args = ap.parse_args()

    if args.json:
        raw = args.json
    elif args.input == "-":
        raw = sys.stdin.read()
    elif args.input:
        raw = Path(args.input).read_text(encoding="utf-8")
    else:
        return fail("需要輸入 JSON：檔案路徑、-（stdin）或 --json")
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as e:
        return fail(f"JSON 解析失敗：{e}")

    for key in ["出貨日", "型號", "料號", "客戶", "明細"]:
        if not data.get(key):
            return fail(f"缺欄位：{key}")
    details = data["明細"]
    if not isinstance(details, list) or not details:
        return fail("明細不可為空")

    rows = []
    total = 0
    for i, d in enumerate(details, 1):
        qty = d.get("數量")
        if not isinstance(qty, (int, float)) or isinstance(qty, bool):
            return fail(f"明細第 {i} 筆數量不是數字：{qty!r}")
        total += int(qty)
        row = []
        for h in HEADERS:
            v = d.get(h, "")
            row.append(int(qty) if h == "數量" else ("" if v is None else str(v)))
        rows.append(row)
    declared = data.get("總數量")
    if declared is not None and int(declared) != total:
        return fail(f"總數量不符：輸入 {declared}，明細合計 {total}")

    short = data.get("客戶簡稱") or data["客戶"]
    title = data.get("標題") or f"{short} {data['型號']} 出貨安排（{data['出貨日']}）"
    info = (f"型號：{data['型號']}　料號：{data['料號']}　"
            f"總數量：{total} 顆　客戶：{data['客戶']}")
    mmdd = data["出貨日"][5:].replace("-", "")
    sheet = data.get("工作表") or f"{short}{mmdd}出貨"
    sheet = re.sub(r"[\[\]:*?/\\]", "", str(sheet))[:31]

    write_table_xlsx(args.output, sheet, title, info, rows, total)
    reexported = False
    if not args.no_libreoffice:
        reexported = libreoffice_reexport(args.output)

    # 讀回驗證
    back = read_xlsx(args.output)
    back_total, back_rows = None, 0
    for row in back:
        if row and len(row) > QTY_COL and row[5] == "合計":
            back_total = row[QTY_COL]
        elif row and row[0] and row[0] not in ("區域",):
            back_rows += 1
    verified = (back_total == total and back_rows == len(rows) + 2)
    print(json.dumps({
        "ok": verified,
        "output": str(Path(args.output).resolve()),
        "sheet": sheet,
        "rows": len(rows),
        "total": total,
        "libreoffice_reexported": reexported,
        "readback_total": back_total,
        "readback_rows_incl_title_info": back_rows,
    }, ensure_ascii=False, indent=2))
    return 0 if verified else 1


if __name__ == "__main__":
    sys.exit(main())
