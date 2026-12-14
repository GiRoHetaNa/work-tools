#!/usr/bin/env python3
"""查料號工具（標準函式庫版）。

依型號關鍵字查料號型號對照表，回 JSON：全部符合的料號（含各版本）
與用 | 串好的字串。不可只挑一個版本。
用法：
  code_lookup.py FXH100S3 FTN50 FTN100 NPA155 --archive-dir work
"""
import argparse
import csv
import json
import sys
from pathlib import Path


def main():
    ap = argparse.ArgumentParser(description="查料號")
    ap.add_argument("queries", nargs="+", help="型號關鍵字，可多個")
    ap.add_argument("--archive-dir", required=True, help="work 資料夾")
    args = ap.parse_args()

    mapping_path = Path(args.archive_dir) / "料號型號對照表.csv"
    if not mapping_path.exists():
        print(json.dumps({"ok": False, "error": f"找不到對照表：{mapping_path}"},
                         ensure_ascii=False))
        return 1
    with open(mapping_path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))

    results = {}
    all_codes = []
    for q in args.queries:
        hits = [r for r in rows
                if q.upper() in r["型號"].upper() or q.upper() in r["品名"].upper()]
        results[q] = [{"料號": r["料號"], "型號": r["型號"], "品名": r["品名"]}
                      for r in hits]
        all_codes.extend(r["料號"] for r in hits)
    print(json.dumps({"ok": True, "results": results,
                      "pipe": "|".join(all_codes)},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
