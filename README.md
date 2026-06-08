# word2pdf

純 Python 實作的 Word（.docx）轉 PDF 工具，支援中文編號清單、縮排、粗體與底線等格式，**不需安裝 Microsoft Word、LibreOffice 或 Pandoc**。

## 功能特色

- **純 Python，零外部執行檔依賴**：只需要 [PyMuPDF](https://github.com/pymupdf/PyMuPDF) 與系統內建的微軟正黑體字型（`msjh.ttc`、`msjhbd.ttc`）
- **格式檢測**：自動辨識
  - 標準 OOXML（`.docx`）→ 轉換為 PDF
  - IRM 加密文件（看似 `.docx` 實為加密容器）→ 產生說明 PDF
  - 舊版 `.doc`（OLE 複合檔）→ 產生說明 PDF
- **格式還原**：
  - 中文編號清單（一、二、三…）與阿拉伯數字子項（1. 2. 3.）
  - 段落縮排（pPr/ind 屬性，含 hanging indent）
  - 每個 run 的粗體、斜體、底線與字級
  - 軟換行（`<w:br/>`）、tab 對齊
  - 段落對齊（左／置中／右）
- **CJK 字型 subset**：產出的 PDF 約 150–270 KB（未做 subset 會超過 30 MB）

## 環境需求

- Windows 10/11（使用系統字型 `C:\Windows\Fonts\msjh.ttc`、`msjhbd.ttc`）
- Python 3.10+
- PyMuPDF：`pip install pymupdf`

## 使用方式

1. 將要轉換的 Word 檔放入 `./source/` 目錄
2. 執行：
   ```powershell
   python word2pdf.py
   ```
3. 轉換結果輸出至 `./result/` 目錄（同名 `.pdf`）

預設行為：
- 若 `result/` 已有同名 PDF，會自動跳過（避免重複轉換）
- 終端會顯示每一份檔案的格式類別與處理結果

## 限制

- 不處理表格內容的格線繪製（僅取出表格中文字段落）
- 不處理頁首／頁尾、頁碼
- 不處理圖片
- IRM 加密檔（看似 docx 實為加密容器）無法解密，會產生說明 PDF 取代

## 授權

MIT
