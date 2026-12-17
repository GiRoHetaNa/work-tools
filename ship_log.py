#!/usr/bin/env python3
"""出貨記錄歸檔工具（標準函式庫版）。

把一筆出貨記錄 append 到出貨記錄.csv（預設 NAS /volume1/work/出貨記錄.csv）。
欄位：日期,單號,數量,機種,用途,客戶,客戶訂單號碼。

寫入前先驗證：
- 日期/單號/數量/機種/用途/客戶 六欄不可空。
- 數量必須是正整數，不可為「未寫」。
- 客戶訂單號碼可空（IGL 開頭的賠償品本來就沒有客戶訂單號碼；
  非 IGL 又空白時給警告、不擋）。
驗證不過就回報缺哪欄，不硬寫。寫入前備份原檔
（出貨記錄.csv.bak-YYYYMMDD，遇同日備份再加時間），
寫入後讀回驗證筆數與最後一筆內容。

用法：
  ship_log.py --date 2026-12-22 --no IFE-26120101 --qty 100 \
      --model FTN100-12IFR --purpose 出貨 --customer 台灣大哥大
  ship_log.py --json '{"日期":"2026-12-22","單號":"IFE-26120101",...}'
  ship_log.py --date ... --dry-run        # 只驗證，不寫入、不備份
  ship_log.py --date ... --csv /path/出貨記錄.csv
"""
import argparse
import csv
import json
import shutil
import sys
from datetime import date, datetime
from pathlib import Path

HEADERS = ["日期", "單號", "數量", "機種", "用途", "客戶", "客戶訂單號碼"]
CORE = ["日期", "單號", "數量", "機種", "用途", "客戶"]


def validate(rec):
    """回 (errors, warnings)。"""
    errors, warnings = [], []
    for key in CORE:
        v = rec.get(key)
        if v is None or (isinstance(v, str) and not v.strip()):
            errors.append(f"缺欄位：{key}")
    if "日期" not in " ".join(errors):
        try:
            date.fromisoformat(str(rec.get("日期")).strip())
        except (ValueError, TypeError):
            errors.append(f"日期格式不對（要 YYYY-MM-DD）：{rec.get('日期')!r}")
    qty = rec.get("數量")
    if qty is not None and str(qty).strip():
        if str(qty).strip() == "未寫":
            errors.append("數量不可為「未寫」")
        else:
            try:
                n = int(str(qty).strip())
                if n <= 0:
                    errors.append(f"數量必須是正整數：{qty!r}")
            except ValueError:
                errors.append(f"數量不是整數：{qty!r}")
    order = rec.get("客戶訂單號碼")
    no = str(rec.get("單號") or "")
    if (order is None or not str(order).strip()) \
            and not no.startswith("IGL"):
        warnings.append("客戶訂單號碼未填（非 IGL 單號，確認無誤再寫入）")
    return errors, warnings


def read_rows(csv_path):
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if not rows:
        return None, []
    return rows[0], [r for r in rows[1:] if any(c.strip() for c in r)]


def main():
    ap = argparse.ArgumentParser(description="出貨記錄歸檔")
    ap.add_argument("--date", help="出貨日期 YYYY-MM-DD")
    ap.add_argument("--no", help="單號，如 IFE-26120101 / IGL-26120009")
    ap.add_argument("--qty", help="數量（顆）")
    ap.add_argument("--model", help="機種，如 FTN100-12IFR")
    ap.add_argument("--purpose", help="用途，如 出貨 / 備品")
    ap.add_argument("--customer", help="客戶")
    ap.add_argument("--customer-order", default="", help="客戶訂單號碼（可空）")
    ap.add_argument("--json", help="直接給一筆記錄的 JSON 字串")
    ap.add_argument("--csv", help="出貨記錄.csv 路徑（預設 <archive-dir>/出貨記錄.csv）")
    ap.add_argument("--archive-dir", default="/volume1/work",
                    help="work 資料夾（預設 /volume1/work）")
    ap.add_argument("--dry-run", action="store_true",
                    help="只驗證與預覽，不備份、不寫入")
    args = ap.parse_args()

    if args.json:
        try:
            rec_in = json.loads(args.json)
        except json.JSONDecodeError as e:
            print(json.dumps({"ok": False, "error": f"JSON 解析失敗：{e}"},
                             ensure_ascii=False))
            return 1
        rec = {h: rec_in.get(h, "") for h in HEADERS}
    else:
        rec = {"日期": args.date or "", "單號": args.no or "",
               "數量": args.qty or "", "機種": args.model or "",
               "用途": args.purpose or "", "客戶": args.customer or "",
               "客戶訂單號碼": args.customer_order or ""}
    rec = {k: (str(v).strip() if v is not None else "") for k, v in rec.items()}
    if rec["數量"]:
        try:
            rec["數量"] = str(int(rec["數量"]))
        except ValueError:
            pass  # 讓 validate 報錯

    csv_path = Path(args.csv) if args.csv else Path(args.archive_dir) / "出貨記錄.csv"
    if not csv_path.exists():
        print(json.dumps({"ok": False, "error": f"找不到記錄檔：{csv_path}"},
                         ensure_ascii=False))
        return 1
    header, rows = read_rows(csv_path)
    if header != HEADERS:
        print(json.dumps({"ok": False,
                          "error": f"記錄檔表頭不符：{header}，預期 {HEADERS}"},
                         ensure_ascii=False))
        return 1

    errors, warnings = validate(rec)
    if errors:
        print(json.dumps({"ok": False, "dry_run": args.dry_run,
                          "record": rec, "errors": errors,
                          "warnings": warnings,
                          "csv": str(csv_path), "rows_now": len(rows)},
                         ensure_ascii=False, indent=2))
        return 1

    new_row = [rec[h] for h in HEADERS]
    if args.dry_run:
        print(json.dumps({"ok": True, "dry_run": True,
                          "record": rec, "warnings": warnings,
                          "csv": str(csv_path), "rows_now": len(rows),
                          "rows_after": len(rows) + 1,
                          "would_append": new_row},
                         ensure_ascii=False, indent=2))
        return 0

    stamp = datetime.now().strftime("%Y%m%d")
    backup = csv_path.with_name(csv_path.name + f".bak-{stamp}")
    if backup.exists():
        backup = csv_path.with_name(
            csv_path.name + ".bak-" + datetime.now().strftime("%Y%m%d-%H%M%S"))
    shutil.copyfile(csv_path, backup)

    with open(csv_path, encoding="utf-8-sig") as f:
        content = f.read()
    prefix = "" if content.endswith("\n") or not content else "\n"
    with open(csv_path, "a", encoding="utf-8", newline="") as f:
        if prefix:
            f.write(prefix)
        csv.writer(f, lineterminator="\n").writerow(new_row)

    _, rows_after = read_rows(csv_path)
    verified = len(rows_after) == len(rows) + 1 and rows_after[-1] == new_row
    print(json.dumps({"ok": verified, "dry_run": False,
                      "record": rec, "warnings": warnings,
                      "csv": str(csv_path), "backup": str(backup),
                      "rows_before": len(rows), "rows_after": len(rows_after),
                      "verified_last_row": rows_after[-1] if rows_after else None},
                     ensure_ascii=False, indent=2))
    return 0 if verified else 1


if __name__ == "__main__":
    sys.exit(main())
