#!/usr/bin/env python3
"""ERP 地址碼模糊查詢工具（標準函式庫版）。

輸入關鍵字，模糊比對說明／地址／收貨人，回 JSON。
多個關鍵字以空白分隔，全部都要符合（AND）。
純數字關鍵字也會比對地址碼本身（精確符合排最前面）。

用法：
  address_lookup.py 工九路 --archive-dir work
  address_lookup.py 台南 善化 --archive-dir work
  address_lookup.py 1535 --archive-dir work
  address_lookup.py 工九路 --file ERP地址碼-整理版.xlsx --limit 50
"""
import argparse
import glob
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from inventory_organize import read_xlsx


def norm(s):
    """去空白、全形轉半形、小寫，供模糊比對。"""
    s = str(s or "")
    s = s.translate({0xFF01 + i: 0x21 + i for i in range(94)})
    s = s.replace("　", "")
    return re.sub(r"\s+", "", s).lower()


def find_file(archive_dir):
    d = Path(archive_dir)
    exact = d / "ERP地址碼-整理版.xlsx"
    if exact.exists():
        return str(exact)
    files = sorted(glob.glob(str(d / "ERP地址碼*.xlsx")))
    return files[-1] if files else None


def main():
    ap = argparse.ArgumentParser(description="ERP 地址碼模糊查詢")
    ap.add_argument("query", nargs="+", help="關鍵字，可多個，如：工九路")
    ap.add_argument("--archive-dir", help="work 資料夾（找 ERP地址碼-整理版.xlsx）")
    ap.add_argument("--file", help="直接指定地址碼 xlsx 檔")
    ap.add_argument("--limit", type=int, default=20, help="最多回幾筆（預設 20）")
    args = ap.parse_args()

    path = args.file or (find_file(args.archive_dir) if args.archive_dir else None)
    if not path or not Path(path).exists():
        print(json.dumps({"ok": False, "error": "找不到 ERP 地址碼表"},
                         ensure_ascii=False))
        return 1

    keywords = [norm(k) for k in args.query if norm(k)]
    rows = read_xlsx(path)
    results = []
    for row in rows[1:]:
        if not row or row[0] is None:
            continue
        code = str(int(row[0])) if isinstance(row[0], float) else str(row[0]).strip()
        desc = str(row[1] or "").strip() if len(row) > 1 else ""
        addr = str(row[2] or "").strip() if len(row) > 2 else ""
        person = str(row[3] or "").strip() if len(row) > 3 else ""
        phone = str(row[4] or "").strip() if len(row) > 4 else ""
        haystack = norm(desc) + norm(addr) + norm(person)
        exact_code = any(k == code for k in keywords)
        if not exact_code and not all(k in haystack for k in keywords):
            continue
        # 排序分數：地址碼精確 > 說明符合 > 收貨人符合 > 地址符合
        score = 0
        if exact_code:
            score += 100
        for k in keywords:
            if k in norm(desc):
                score += 10
            if k in norm(person):
                score += 5
            if k in norm(addr):
                score += 3
        results.append((score, {
            "地址碼": code, "說明": desc, "地址": addr,
            "收貨人": person, "電話": phone,
        }))

    results.sort(key=lambda x: (-x[0], int(x[1]["地址碼"])
                                if x[1]["地址碼"].isdigit() else 0))
    total = len(results)
    out = [r for _, r in results[:args.limit]]
    print(json.dumps({"ok": True, "source": path,
                      "query": " ".join(args.query),
                      "count": total, "shown": len(out),
                      "results": out}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
