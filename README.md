# 准用證 PDF 分割與 Excel 累積更新網站

## 功能
- 上傳掃描的准用證 PDF（每份 2 頁）
- 自動分割並命名：`年份 大廈名稱L機號.pdf`（例：`2026 重慶大廈L1.pdf`）
- 用 Location ID 更新 Excel Master list：
  - 欄位 O：準用證到期日
  - 欄位 P：5 年檢到期日
  - 欄位 S：收到準用證日期（上傳當日）
- 找不到的 Location ID 會在最底新增一列（只填 I、J、N、O、P、S）
- **Excel 會一直累積保存**，不會每次重置
- 下載 ZIP（所有分割後的 PDF + 更新後的 Excel）

## 安裝與執行

```bash
# 安裝依賴
pip install -r requirements.txt

# 確保系統有 tesseract 與 poppler
# Ubuntu/Debian:
# sudo apt install tesseract-ocr poppler-utils

# 中文語言資料已包含在 tessdata/ 資料夾（chi_tra.traineddata）
# 如需更新，可從 https://github.com/tesseract-ocr/tessdata 下載 chi_tra.traineddata 放到 tessdata/

# 初始 Excel 已放在 data/master.xlsx
# 之後所有更新都會累積在這個檔案

# 啟動
python app.py
```

開啟瀏覽器到 http://localhost:5000

## 注意事項
- OCR 準確度取決於掃描品質。建議掃描清晰、正放。
- 如果大廈名稱或日期提取不準，可手動檢查下載的 Excel。
- Excel 有多個工作表，程式只修改「Master list」工作表，其他工作表完整保留。
- 檔案大小限制 200MB。
