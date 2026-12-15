# work-tools

工作用整理程式備份。只放程式，不放料號對照表等資料檔。

- `inventory_organize.py` — 庫存表整理、驗證合計、歸檔
- `factory_schedule.py` — 工廠排程整理，依料號對照表篩選
- `merge_work.py` — 庫存＋排程整合檔（摘要＋庫存表＋工廠排程）
- `stock_check.py` — 查最新庫存
- `code_lookup.py` — 查料號（同型號列出所有版本）
- `ship_notice.py` — 出貨通知草稿產生（範本填空，不寄信，寄出前須審核）

## ship_notice.py 用法

```bash
python3 ship_notice.py --model FTN50-12IFR --qty 1 \
    --dest 亞力新莊廠 --recipient 呂靜怡 --order IGL-26120009
```

輸出收件人、副本、主旨、內文。`--order` 可省略，`--to`/`--cc` 可改收件人，
`--out 檔案` 寫入檔案。
