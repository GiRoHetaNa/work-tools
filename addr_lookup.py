#!/usr/bin/env python3
"""ERP 地址碼查詢工具（標準函式庫版）。

同時搜尋兩份 ERP 地址資料（ERP地址碼-整理版.xlsx 與
ERP地址碼-31017-整理版.xlsx），回 JSON。兩份資料的地址碼會重號，
出處不同就是不同的碼，結果會註明出處。

比對方式：多個關鍵字以空白分隔。
- 完整符合：所有關鍵字都出現在 說明+地址+收貨人+備註 裡。
- 部分符合：只符合第一個關鍵字（或其前兩字）者，附在後面供判斷。
無收貨人且無電話的「空殼筆」標記 疑似無效=True，
排序時資料完整的筆一律排在空殼筆前面。

用法：
  addr_lookup.py 捷航 汐止 --archive-dir work
  addr_lookup.py 仟力中區 --archive-dir /volume1/work
  addr_lookup.py 威爾 台南 --files A.xlsx B.xlsx --limit 30
"""
import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from inventory_organize import read_xlsx

FILES = ["ERP地址碼-整理版.xlsx", "ERP地址碼-31017-整理版.xlsx"]
COLUMNS = ["地址碼", "說明", "地址", "收貨人", "電話", "備註"]


def norm(s):
    """去空白、全形轉半形、小寫，供模糊比對。"""
    s = str(s or "")
    s = s.translate({0xFF01 + i: 0x21 + i for i in range(94)})
    s = s.replace("　", "")
    return re.sub(r"\s+", "", s).lower()


def fmt_code(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return str(int(v))
    return str(v).strip()


def load_rows(path):
    rows = read_xlsx(path)
    if not rows:
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    idx = {name: (header.index(name) if name in header else None)
           for name in COLUMNS}
    out = []
    for row in rows[1:]:
        def get(name):
            i = idx[name]
            if i is None or i >= len(row) or row[i] is None:
                return ""
            return str(row[i]).strip()
        code = fmt_code(row[idx["地址碼"]]) if idx["地址碼"] is not None \
            and idx["地址碼"] < len(row) else ""
        if not code:
            continue
        person, phone = get("收貨人"), get("電話")
        out.append({
            "地址碼": code,
            "名稱": get("說明"),
            "地址": get("地址"),
            "聯絡人": person,
            "電話": phone,
            "備註": get("備註"),
            "出處": Path(path).name,
            "疑似無效": not person and not phone,
        })
    return out


def main():
    ap = argparse.ArgumentParser(description="ERP 地址碼查詢（兩份資料合併）")
    ap.add_argument("query", nargs="+", help="關鍵字，可多個，如：捷航 汐止")
    ap.add_argument("--archive-dir", default="/volume1/work",
                    help="兩份 ERP 地址碼表所在資料夾（預設 /volume1/work）")
    ap.add_argument("--files", nargs="+", help="直接指定地址碼 xlsx 檔（可多個）")
    ap.add_argument("--limit", type=int, default=20, help="最多回幾筆（預設 20）")
    args = ap.parse_args()

    if args.files:
        paths = [p for p in args.files if Path(p).exists()]
    else:
        paths = [str(Path(args.archive_dir) / f) for f in FILES
                 if (Path(args.archive_dir) / f).exists()]
    if not paths:
        print(json.dumps({"ok": False, "error": "找不到 ERP 地址碼表"},
                         ensure_ascii=False))
        return 1

    keywords = [norm(k) for k in args.query if norm(k)]
    first = keywords[0]
    stem = first[:2] if len(first) > 2 else None
    results = []
    for path in paths:
        for r in load_rows(path):
            hay = norm(r["名稱"]) + norm(r["地址"]) + norm(r["聯絡人"]) \
                + norm(r["備註"])
            code_hit = any(k and k.lstrip("0") == r["地址碼"].lstrip("0")
                           and k.lstrip("0") for k in keywords)
            if code_hit or all(k in hay for k in keywords):
                tier = 0
            elif first in hay:
                tier = 1
            elif stem and stem in norm(r["名稱"]):
                tier = 2
            else:
                continue
            score = 100 if code_hit else 0
            for k in keywords:
                if k in norm(r["名稱"]):
                    score += 10
                if k in norm(r["聯絡人"]):
                    score += 5
                if k in norm(r["地址"]):
                    score += 3
                if k in norm(r["備註"]):
                    score += 1
            r["符合程度"] = {0: "完整", 1: "部分", 2: "部分"}[tier]
            results.append((r["疑似無效"], tier, -score, r))

    results.sort(key=lambda x: (x[0], x[1], x[2],
                                x[3]["出處"], x[3]["地址碼"]))
    total = len(results)
    out = [r for *_ , r in results[:args.limit]]
    print(json.dumps({"ok": True, "sources": paths,
                      "query": " ".join(args.query),
                      "count": total, "shown": len(out),
                      "results": out}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
