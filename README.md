# 電傳謄本結構化（tw-telereport-structurer）

把「高雄市地政電傳全方位地籍資料查詢系統」下載的**電傳謄本 PDF** 自動解析成結構化 JSON — 透過文字解析與 OCR 辨識欄位、整理土地/建物清單、產出可程式化處理的資料。

> **僅供台灣地區使用**。輸入來源為「電傳謄本」(有表格框線那種)；一般「全國地政電子謄本」請改用 [tw-transcript-structurer](https://github.com/windskyshao/tw-transcript-structurer)。本工具會自動辨識並跳過電子謄本。

## 主要功能

| 功能 | 說明 |
|---|---|
| 電傳謄本 PDF 解析 | 文字型直接擷取；向量繪圖型/掃描圖片型自動改用整頁 OCR（RapidOCR）|
| 結構化輸出 | 土地/建物標示部、所有權部、他項權利部 → JSON / TXT / Excel |
| 建物標示部完整化 | 層次/層次面積、附屬建物、共有部分、停車位攤平成索引欄位 |
| 土增稅資訊 | 前次移轉現值多筆攤平（年月N/地價N/歷次取得權利範圍N）|
| 多筆合併 | 個別地號 → 地段總覽 → 跨地段全局總覽 |
| 主程式整合 | 由「地籍資料查詢系統」啟動時，輸出 main.py 物件編輯可載入的合併 JSON |
| GUI 介面 | tkinter；載入掃描可暫停/中斷、地號清單可勾選、輸出格式/範圍可選 |

## 安裝與使用

一般使用者**不需自行安裝**：透過「地籍資料查詢系統」主程式的自動更新即可取得最新版 exe。

開發者執行原始碼：

```bash
python GUI_telereport.py
```

打包單一 exe（版本取自 telereport_simple.__version__）：

```bash
pyinstaller 電傳謄本結構化.spec --noconfirm
```

## 相依套件

- Python 3.9+
- PyMuPDF (fitz)、RapidOCR (rapidocr_onnxruntime)、onnxruntime、pandas、openpyxl、Pillow、numpy、opencv-python

## 版本

最新版見 [Releases](https://github.com/windskyshao/tw-telereport-structurer/releases)。
