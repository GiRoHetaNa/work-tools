# work-tools

工作用整理程式備份。只放程式，不放料號對照表等資料檔。

- `inventory_organize.py` — 庫存表整理、驗證合計、歸檔
- `factory_schedule.py` — 工廠排程整理，依料號對照表篩選
- `merge_work.py` — 庫存＋排程整合檔（摘要＋庫存表＋工廠排程）
- `stock_check.py` — 查最新庫存
- `code_lookup.py` — 查料號（同型號列出所有版本）
- `ship_notice.py` — 出貨通知草稿產生（範本填空，不寄信，寄出前須審核）
- `出廠測試報告產生器.html` — 出廠測試報告產生器（單一 HTML，離線可用）

## ship_notice.py 用法

```bash
python3 ship_notice.py --model FTN50-12IFR --qty 1 \
    --dest 亞力新莊廠 --recipient 呂靜怡 --order IGL-26120009
```

輸出收件人、副本、主旨、內文。`--order` 可省略，`--to`/`--cc` 可改收件人，
`--out 檔案` 寫入檔案。

## 出廠測試報告產生器.html 用法

用瀏覽器直接開啟即可，不需網路。填電池型號、顆數、日期、作成人，
即時預覽報告版面；客戶名稱選填（勾選才顯示在型號旁邊），
內阻列可開關、內阻範圍可填（預設 3.6–3.9 mΩ），FV 照原範本邏輯產生。
可列印／存 PDF，也可下載 Excel（.xlsx，版面照原範本，數值用目前預覽的）。
