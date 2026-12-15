#!/usr/bin/env python3
"""出貨通知草稿產生器：固定格式範本填空，只產出草稿，不寄信。

寄出前須經使用者審核確認。

用法：
    python3 ship_notice.py --model FTN50-12IFR --qty 1 \
        --dest 亞力新莊廠 --recipient 呂靜怡 --order IGL-26120009

輸出：收件人、副本、主旨、內文。--out 指定檔案則寫入檔案。
"""
import argparse
import sys

DEFAULT_TO = "林靜悅 <yua841@yuasa.com.tw>, 李守文 <yua115b@yuasa.com.tw>"
DEFAULT_CC = "鄧哲瑋 <goodday@yuasa.com.tw>"


def build(model, qty, dest, recipient, order=None):
    subject = f"電池備品出貨通知 {model} {qty}顆"
    lines = [
        "靜悅您好，",
        "",
        "請安排出貨：",
        f"- 品項：{model} {qty} 顆",
        f"- 寄送：{dest}",
        f"- 收件人：{recipient}",
    ]
    if order:
        lines.append(f"- 單號：{order}")
    lines += ["", "謝謝。", "湯淺電池 營業5課 鄧哲瑋"]
    return subject, "\n".join(lines)


def main():
    p = argparse.ArgumentParser(description="出貨通知草稿產生器（不寄信）")
    p.add_argument("--model", required=True, help="型號，如 FTN50-12IFR")
    p.add_argument("--qty", required=True, type=int, help="數量（顆）")
    p.add_argument("--dest", required=True, help="寄送地點，如 亞力新莊廠")
    p.add_argument("--recipient", required=True, help="收件人姓名")
    p.add_argument("--order", help="單號（可選）")
    p.add_argument("--to", default=DEFAULT_TO, help="收件人（預設靜悅、守文）")
    p.add_argument("--cc", default=DEFAULT_CC, help="副本（預設鄧哲瑋公司信箱）")
    p.add_argument("--out", help="輸出到檔案（預設 stdout）")
    args = p.parse_args()

    subject, body = build(args.model, args.qty, args.dest,
                          args.recipient, args.order)
    text = (f"收件人：{args.to}\n副本：{args.cc}\n主旨：{subject}\n\n{body}\n")
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"已寫入 {args.out}", file=sys.stderr)
    else:
        sys.stdout.write(text)


if __name__ == "__main__":
    main()
