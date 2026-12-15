# work-tools

工作用整理程式備份。只放程式，不放料號對照表等資料檔。

- `inventory_organize.py` — 庫存表整理、驗證合計、歸檔
- `factory_schedule.py` — 工廠排程整理，依料號對照表篩選
- `merge_work.py` — 庫存＋排程整合檔（摘要＋庫存表＋工廠排程）
- `stock_check.py` — 查最新庫存
- `code_lookup.py` — 查料號（同型號列出所有版本）
- `ship_notice.py` — 出貨通知草稿產生（範本填空，不寄信，寄出前須審核）
- `damn_job.html` — 出廠測試報告／授權書（密碼鎖定，內容加密內嵌；授權書公司圓章可勾選、可拖移，下載 PDF／Word；出廠測試報告橫向分頁、每頁重複表頭）
- `address_lookup.py` — ERP 地址碼模糊查詢（關鍵字比對說明／地址／收貨人，輸出 JSON）
- `address_lookup.html` — 爛透的ERP地址系統（31002／31017 地址碼模糊查詢，可分客戶代碼篩選；資料 AES-GCM 加密內嵌，輸入密碼解密查詢）
- `quotation.html` — 報價單產生器（密碼鎖定，內容加密內嵌；照公司報價單格式，表頭置中、Google 開源字體，客戶資料不預填；項目備註可填，有效期間依工作天數自動計算；公司圓章可勾選、可拖移，手機適配，可下載 PDF（直向一頁，圓章與 TOPLITE 位置照預覽）；表頭參數已定版）
- `stamp-drag.html` — 拖移蓋章（密碼鎖定，內容加密內嵌；上傳 PDF／文件圖片後拖移公司圓章到要蓋的位置，PDF 多頁可切換、每頁章位置分別記，文件只在本機處理不上傳；可調大小／旋轉／濃淡，手機適配，可下載 PNG 或列印／存 PDF）
- `pdf-libs.js` — html2canvas + jsPDF（MIT），工具直接產生 PDF 用，不經瀏覽器列印
- `capacity_test.html` — 電池容量測試報告產生器（只能選 1／2／8 小時：1 小時放電 -65A、2 小時放電 -36.2A、8 小時充電 +10.0A 至 8:30；每 16 顆一組：電壓記錄表＋統計表＋曲線圖，數值邏輯照各原 Excel 隨機公式，可下載 PDF（直向，每組 3 頁）、下載 Excel；也可上傳原始數據 xlsx／xls／csv／txt 自動排版成報告）

## ship_notice.py 用法

```bash
python3 ship_notice.py --model FTN50-12IFR --qty 1 \
    --dest 亞力新莊廠 --recipient 呂靜怡 --order IGL-26120009
```

輸出收件人、副本、主旨、內文。`--order` 可省略，`--to`/`--cc` 可改收件人，
`--out 檔案` 寫入檔案。

## damn_job.html 用法

用瀏覽器直接開啟即可，不需網路。填電池型號、顆數、日期、作成人，
即時預覽報告版面；客戶名稱選填（勾選才顯示在型號旁邊），
內阻列可開關、內阻範圍可填（預設 3.6–3.9 mΩ），FV 照原範本邏輯產生。
可下載 PDF（A4 橫向，欄高固定不壓縮，顆數多時自動分頁、每頁都有表頭、作成簽名在最後一頁），也可下載 Excel（.xlsx，版面照原範本，數值用目前預覽的；列印時表頭列每頁重複、不壓縮成一頁）。

授權書：頁面上方切換「授權書」，填型號、業主、案號、案名、客戶、產地、日期，
即時預覽（版面照正確版 PDF：信頭、標題「授權書」、內文粗體、產地靠右、~特此證明~ 在中右、TOPLITE 與日期在右下），
寄客戶用「下載 PDF」產出 PDF 檔，也可下載 Word（可編輯 .docx）。公司圓章可勾選、可拖移（2.77×2.81cm，蓋在 ~特此證明~ 右上方）；整支程式密碼鎖定、內容加密內嵌，章圖不公開。
網頁版：https://girohetana.github.io/work-tools/damn_job.html

## 網頁版工具（GitHub Pages）

- **DAMN WORK（天殺的工作，所有連結集中）**：https://girohetana.github.io/work-tools/

- 工作小工具（庫存表整理＋工廠排程整理，瀏覽器本機處理不上傳）：https://girohetana.github.io/work-tools/work_tools.html
- 出廠測試報告／授權書：https://girohetana.github.io/work-tools/damn_job.html
- 爛透的ERP地址系統：https://girohetana.github.io/work-tools/address_lookup.html
- 電池容量測試報告產生器：https://girohetana.github.io/work-tools/capacity_test.html
- 報價單產生器：https://girohetana.github.io/work-tools/quotation.html
- 拖移蓋章：https://girohetana.github.io/work-tools/stamp-drag.html
