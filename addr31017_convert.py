#!/usr/bin/env python3
"""把 ERP axmi221 匯出檔（ocd 表 dump，16 欄）轉成 31017 整理版 6 欄格式。

來源格式（塗素娥寄的 axmi221-*-地址碼-*.xls）：前 4 列是欄位代號/欄寬/
欄位名稱/欄位碼，資料自第 5 列起：
  [序號, 客戶編號, 地址碼(ocd02), 說明(ocd03), 郵遞區號,
   地址-1(ocd221), 地址-2(ocd222), 地址-3(ocd223),
   電話-1, 電話-2, 傳真-1, 傳真-2, 聯絡人-1, 聯絡人-2,
   地址-4(ocd230), 地址-5(ocd231)]
實務上電話/聯絡人欄位全空，聯絡資訊都塞在地址-2/地址-3，本程式負責拆解。

整理版欄位：地址碼、說明、地址、收貨人、電話、備註。
去重規則（沿用 31002 重複清單的既定作法）：地址＋收貨人（正規化後）
皆非空且相同者，只保留最大（最新）地址碼，其餘刪除。

用法：addr31017_convert.py <axmi.xlsx> <out.xlsx>
另印 JSON 統計（總筆數、去重刪除、與 --compare 舊整理版的差異）。
"""
import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from inventory_organize import read_xlsx

PHONE_RE = re.compile(
    r"(?<!\d)\(?0\d{1,3}\)?[-\s]*\d{3,4}[-\s]*\d{3,4}"
    r"(?:\s*(?:分機|#|轉)\s*\d+)?(?!\d)"
    r"|(?<!\d)0\d{8,9}(?!\d)")
NOTE_HINTS = ("到貨", "早上", "下午", "上午", "請", "司機", "堆高機",
              "聯繫", "出車", "抵達", "貨車", "園區")


def s(v):
    return str(v).strip() if v is not None else ""


def clean_phone(m):
    return re.sub(r"\s+", "", m)


def extract_contact(seg):
    """從地址-2/地址-3 拆出 (收貨人, 電話, 剩餘備註)。"""
    t = seg.strip()
    t = re.sub(r"^(收貨人|收件人|聯絡人)\s*[:：]?\s*", "", t)
    phones = PHONE_RE.findall(t)
    phone = " ".join(clean_phone(p) for p in phones)
    rest = PHONE_RE.sub(" ", t)
    rest = re.sub(r"(聯絡人|收貨人|收件人)\s*[:：]?", " ", rest)
    rest = re.sub(r"(電話|TEL|Tel|tel)\s*[:：]?", " ", rest)
    rest = re.sub(r"[:：/、,，·]+", " ", rest)
    rest = re.sub(r"\s+", "", rest)
    if rest.endswith("收"):
        rest = rest[:-1]
    if rest and is_address_like(rest):
        leftover = re.sub(r"\s+", " ", PHONE_RE.sub(" ", seg)).strip()
        return "", phone, leftover
    if rest and (re.search(r"\d+/\d+", rest) or re.search(r"\d+:\d+", rest)
                 or any(k in rest for k in NOTE_HINTS)):
        # 備註型字串：若開頭有一段像人名（備註觸發點之前），仍拆出收貨人
        cut = len(rest)
        for pat in (r"\d+/\d+", r"\d+:\d+"):
            m = re.search(pat, rest)
            if m:
                cut = min(cut, m.start())
        for k in NOTE_HINTS:
            i = rest.find(k)
            if i >= 0:
                cut = min(cut, i)
        prefix = re.sub(r"^(聯絡人|收貨人|收件人)", "", rest[:cut])
        leftover = re.sub(r"\s+", " ", PHONE_RE.sub(" ", seg)).strip()
        if prefix and not re.search(r"\d", prefix) and (
                len(prefix) <= 8 or prefix.endswith(("先生", "小姐"))):
            return prefix, phone, rest[cut:] or leftover
        return "", phone, leftover
    return rest, phone, ""


def is_phone_like(seg):
    t = re.sub(r"^(電話|TEL|Tel|tel)\s*[:：]?\s*", "", seg.strip())
    return bool(PHONE_RE.fullmatch(re.sub(r"\s+", "", t)))


def is_address_like(seg):
    t = seg.strip()
    if "收貨人" in t or "收件人" in t or PHONE_RE.search(t):
        return False
    return "號" in t and any(k in t for k in
                             ("路", "街", "巷", "弄", "段", "大道", "里", "村"))


def convert_row(r):
    rr = (list(r) + [""] * 16)[:16]
    code, name = s(rr[2]), s(rr[3])
    a1, a2, a3, a4, a5 = s(rr[5]), s(rr[6]), s(rr[7]), s(rr[14]), s(rr[15])
    addr = a1
    segs = []
    if a2:
        if not addr and is_address_like(a2):
            addr = a2
        else:
            segs.append(a2)
    if a3:
        segs.append(a3)
    if a4:
        segs.append(a4)
    person = phone = ""
    notes = []
    for seg in segs:
        if is_address_like(seg):
            if not is_address_like(addr):
                if addr and addr != name:
                    notes.append(addr)
                addr = seg
            else:
                notes.append(seg)
            continue
        if not person and not phone:
            p, ph, left = extract_contact(seg)
            if p or ph:
                person, phone = p, ph
                if left:
                    notes.append(left)
                continue
            if is_phone_like(seg):
                phone = clean_phone(PHONE_RE.search(seg).group(0))
                continue
            notes.append(seg)
            continue
        if not phone and is_phone_like(seg):
            phone = clean_phone(PHONE_RE.search(seg).group(0))
            continue
        notes.append(seg)
    if a5 and a5 != name:
        notes.append(a5)
    return [code, name, addr, person, phone, " ".join(notes)]


def norm(x):
    x = (x or "").translate({0xFF01 + i: 0x21 + i for i in range(94)})
    return re.sub(r"\s+", "", x)


def dedupe(rows):
    groups = {}
    for i, r in enumerate(rows):
        key = (norm(r[2]), norm(r[3]))
        if key[0] and key[1]:
            groups.setdefault(key, []).append(i)
    drop = set()
    detail = []
    for idxs in groups.values():
        if len(idxs) < 2:
            continue
        def codekey(i):
            c = rows[i][0]
            return (int(c) if c.isdigit() else -1, c)
        keep = max(idxs, key=codekey)
        for i in idxs:
            if i != keep:
                drop.add(i)
                detail.append({"刪除": rows[i][0], "保留": rows[keep][0],
                                "說明": rows[i][1]})
    return [r for i, r in enumerate(rows) if i not in drop], detail


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("out")
    ap.add_argument("--compare", help="舊整理版路徑，做差異統計")
    args = ap.parse_args()

    raw = read_xlsx(args.src)
    data = [r for r in raw[4:] if s(r[2])] if len(raw) > 4 else []
    rows = [convert_row(r) for r in data]
    rows, dropped = dedupe(rows)

    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "工作表1"
    ws.append(["地址碼", "說明", "地址", "收貨人", "電話", "備註"])
    for r in rows:
        ws.append(r)
    wb.save(args.out)

    stats = {"來源筆數": len(data), "去重刪除": len(dropped),
             "去重明細": dropped, "成品筆數": len(rows)}
    if args.compare:
        old = read_xlsx(args.compare)
        oldmap = {}
        for r in old[1:]:
            rr = [s(x) for x in (list(r) + [""] * 6)[:6]]
            if rr[0]:
                oldmap[rr[0]] = rr
        newmap = {r[0]: r for r in rows}
        added = sorted(set(newmap) - set(oldmap))
        removed = sorted(set(oldmap) - set(newmap))
        changed = sorted(c for c in set(newmap) & set(oldmap)
                         if newmap[c] != oldmap[c])
        stats["對舊版"] = {"舊版筆數": len(oldmap), "新增": added,
                           "消失": removed, "異動": changed,
                           "新增數": len(added), "消失數": len(removed),
                           "異動數": len(changed)}
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
