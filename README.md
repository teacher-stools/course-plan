# 學習扶助課程規畫表

老師上傳評量系統的「特定學生測驗報告」，網頁自動合併成課程規畫表（Excel）。學生資料只在瀏覽器裡處理，不會上傳。

網址：https://teacher-stools.github.io/course-plan/

- `index.html`：成品，放到 GitHub Pages（要和 `fonts/` 一起）。單獨打開也能用，只是會改用電腦裡的字型。
- `src/units.js`：三個版本的單元名稱、學習內容與單元的對應。
- `src/options.js`：各科的教學策略、教材資源、學習困難說明選項。策略與資源照各科 2024 範本（數學 V4、國文 V5、英語 V4）；學習困難說明是另外擬的。
- 標頭的學年度與學期依日期自動產生：8 月到隔年 1 月是第一學期，2 月到 7 月是第二學期。
- 網頁以 CSP 禁止對外連線（`connect-src 'none'`），請不要拿掉。
- `fonts/`：jf open 粉圓（Huninn，OFL 授權），放在同一個網站，不連外部。大量改字後可用 `tools/font.py` 重新產生。
- 修改 `src/` 後執行 `python3 tools/build.py` 重新產生 `index.html`；`node tools/check_units.js` 檢查單元對應。

不要把測驗報告或規畫表放進公開的儲存庫，裡面有學生姓名與成績。

JSZip 3.10.1（MIT）內含於 `index.html`。
