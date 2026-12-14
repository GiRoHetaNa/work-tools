#!/usr/bin/env python3
"""查庫存工具（標準函式庫版）。

依料號或型號關鍵字查最新庫存整理表，回 JSON：各料號庫存/通知出貨/能出貨。
用法：
  stock_check.py FXH100-12IFR --archive-dir work
  stock_check.py 00010002 --archive-dir work
"""
import argparse
import glob
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from inventory_organize import read_xlsx


def main():
    ap = argparse.ArgumentParser(description="查庫存")
    ap.add_argument("query", help="料號或型號關鍵字，如 FXH100-12IFR")
    ap.add_argument("--archive-dir", required=True, help="work 資料夾")
    args = ap.parse_args()

    files = sorted(glob.glob(str(Path(args.archive_dir) / "*-庫存表整理.xlsx")))
    if not files:
        print(json.dumps({"ok": False, "error": "找不到庫存整理表"},
                         ensure_ascii=False))
        return 1
    path = files[-1]
    rows = read_xlsx(path)
    q = args.query.strip().upper()
    agg = {}
    for row in rows[1:]:
        if not row or row[0] is None:
            continue
        code, name = str(row[0]).strip(), str(row[1] or "")
        if q != code.upper() and q not in name.upper():
            continue
        a = agg.setdefault(code, {"料號": code, "品名": name,
                                  "庫存": 0, "通知出貨": 0})
        a["庫存"] += int(row[3] or 0)
        a["通知出貨"] += int(row[4] or 0)
    results = []
    for a in agg.values():
        a["能出貨"] = a["庫存"] - a["通知出貨"]
        results.append(a)
    results.sort(key=lambda a: -a["能出貨"])
    print(json.dumps({"ok": True, "source": path, "query": args.query,
                      "results": results}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
