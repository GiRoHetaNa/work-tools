#!/usr/bin/env python3
"""工廠排程整理工具（標準函式庫版）。

從工廠包裝出貨預定表（xlsx）只挑出料號對照表裡有的產品，
整理成一張簡單表：包裝日期/料號/型號/品名/數量/客戶別/訂單別/印刷別/來源。
只輸出 JSON 摘要，呼叫的模型不必讀整份排程，減少流量。

原始檔若是舊版 .xls，先轉成 .xlsx 再餵給本程式。
用法：
  factory_schedule.py <排程.xlsx> --archive-dir work [--from-date YYYY-MM-DD]
"""
import argparse
import csv
import json
import re
import sys
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from inventory_organize import read_xlsx_sheets, write_xlsx

HEADERS = ["包裝日期", "料號", "型號", "品名", "數量", "客戶別", "訂單別", "印刷別", "來源"]
WIDTHS = [12, 11, 16, 52, 9, 18, 11, 10, 10]


def norm(text):
    return re.sub(r"\s+", "", str(text)) if text is not None else ""


def parse_md(value, year):
    """把 '12/14' 或 Excel 日期序號轉成 date，失敗回 None。"""
    if isinstance(value, (int, float)) and value > 40000:
        return date(1899, 12, 30) + timedelta(days=int(value))
    if isinstance(value, str):
        m = re.match(r"\s*(\d{1,2})/(\d{1,2})", value)
        if m:
            try:
                return date(year, int(m.group(1)), int(m.group(2)))
            except ValueError:
                return None
    return None


def sheet_year(rows, fallback):
    for row in rows[:3]:
        for v in row:
            if isinstance(v, str):
                m = re.search(r"(20\d{2})\s*年度", v)
                if m:
                    return int(m.group(1))
    return fallback


def main():
    ap = argparse.ArgumentParser(description="工廠排程整理")
    ap.add_argument("input", help="工廠排程 xlsx（xls 請先轉檔）")
    ap.add_argument("--archive-dir", required=True, help="歸檔資料夾（work）")
    ap.add_argument("--from-date", help="只保留此日期起的排程（預設取檔名日期）")
    ap.add_argument("--mapping", help="料號型號對照表 csv（預設 archive-dir 內）")
    args = ap.parse_args()

    archive = Path(args.archive_dir)
    mapping_path = Path(args.mapping) if args.mapping else archive / "料號型號對照表.csv"
    if not mapping_path.exists():
        print(json.dumps({"ok": False, "error": f"找不到對照表：{mapping_path}"},
                         ensure_ascii=False))
        return 1
    with open(mapping_path, encoding="utf-8-sig", newline="") as f:
        mapping = {r["料號"]: r for r in csv.DictReader(f)}

    # 來源日期：檔名 2026_..._12-11 或 2026-12-11
    name = Path(args.input).name
    src_date = None
    m = re.search(r"(20\d{2})[-_].*?(\d{1,2})-(\d{1,2})", name)
    if m:
        src_date = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    from_date = (date.fromisoformat(args.from_date) if args.from_date
                 else src_date or date.today())

    sheets = read_xlsx_sheets(args.input)
    out_rows = []
    scanned = []
    for sheet_name, rows in sheets.items():
        # 找表頭列：同時有包裝日期與料號
        header_idx = None
        for i, row in enumerate(rows[:6]):
            heads = [norm(v) for v in row]
            if "包裝日期" in heads and "料號" in heads:
                header_idx = i
                break
        if header_idx is None:
            continue
        heads = [norm(v) for v in rows[header_idx]]
        col = {h: heads.index(h) for h in
               ["包裝日期", "訂單別", "客戶別", "印刷別", "備註", "料號"]
               if h in heads}
        if len(col) < 6:
            continue
        scanned.append(sheet_name)
        year = sheet_year(rows, from_date.year)
        prev_month = None
        for row in rows[header_idx + 1:]:
            def get(key):
                i = col[key]
                return row[i] if i < len(row) else None
            raw_date = get("包裝日期")
            # 年份推斷：月份比上一列小代表跨年（列序為時間序）
            probe = parse_md(raw_date, year)
            if probe is not None:
                if prev_month is not None and probe.month < prev_month:
                    year += 1
                    probe = parse_md(raw_date, year)
                prev_month = probe.month
            code = get("料號")
            if isinstance(code, (int, float)):
                code = f"{int(code):08d}"
            if not isinstance(code, str) or code.strip() not in mapping:
                continue
            code = code.strip()
            if probe is None or probe < from_date:
                continue
            # 數量：印刷別與備註之間的機種欄，取其中數字（通常只有一個）
            qty = None
            for i in range(col["印刷別"] + 1, col["備註"]):
                if heads[i] and i < len(row) and isinstance(row[i], (int, float)):
                    qty = int(row[i])
                    break
            if qty is None:
                continue
            out_rows.append([
                probe.isoformat(), code, mapping[code]["型號"],
                str(get("備註") or mapping[code]["品名"]).strip(), qty,
                str(get("客戶別") or "").strip(),
                str(get("訂單別") or "").strip(),
                str(get("印刷別") or "").strip(), sheet_name])

    if not scanned:
        print(json.dumps({"ok": False, "error": "找不到包裝出貨預定表工作表"},
                         ensure_ascii=False))
        return 1
    out_rows.sort(key=lambda r: (r[0], r[1]))
    date_str = (src_date or from_date).isoformat()
    out_path = archive / f"工廠排程-{date_str}整理.xlsx"
    write_xlsx(out_path, HEADERS, out_rows, widths=WIDTHS,
               formula_col=-1, numeric_from=4)

    week_end = from_date + timedelta(days=7)
    this_week = [r for r in out_rows if r[0] < week_end.isoformat()]
    summary = {
        "ok": True,
        "input": args.input,
        "output": str(out_path),
        "from_date": from_date.isoformat(),
        "sheets_scanned": scanned,
        "rows": len(out_rows),
        "codes": len({r[1] for r in out_rows}),
        "qty_total": sum(r[4] for r in out_rows),
        "date_range": [out_rows[0][0], out_rows[-1][0]] if out_rows else [],
        "next_7_days_rows": len(this_week),
        "next_7_days": [
            {"包裝日期": r[0], "料號": r[1], "型號": r[2], "數量": r[4],
             "客戶別": r[5]} for r in this_week[:10]],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
