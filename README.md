# Universal File Converter 全方位檔案格式批量轉換系統

整合圖片（HEIC / JPG / PNG / WEBP / BMP）、PDF、Office 文件（Word / Excel / PPT）、EPUB 電子書與繁體中文 OCR 掃描表格還原的多功能批量轉檔系統。

## 版本說明

本專案提供兩個桌面 GUI 版本，共用核心轉檔引擎 [`converter_core/`](converter_core/)：

1. **公務商用 OCR 表格還原版 (`universal_converter_gui_1.py`) — 11 合 1**
   - 專注辦公文書與圖片互轉（任務 1～11）。
   - 內建 RapidOCR 繁體中文掃描件辨識 + OpenCC 自動簡轉繁（`s2tw`）。
   - 支援 **0° / 90° / 180° / 270° 四向自動轉正**（橫印側躺、上下顛倒自動轉正並將 Word 切換為橫向版面）。
   - 支援 **OpenCV 表格外框與合併儲存格偵測**，於 Word (`.docx`) 與 Excel (`.xlsx`) 自動重建原生表格與合併儲存格。
2. **家用 EPUB + OCR 旗艦版 (`universal_converter_gui.py`) — 15 合 1**
   - 包含上述全部 11 項辦公與 OCR 表格還原功能。
   - 額外支援：EPUB ↔ PDF 互轉、TXT 小說（UTF-8 / Big5 自動章節切分）轉 EPUB、多張圖片／漫畫打包為 EPUB。

## 專案結構

```text
universal-file-converter/
├── converter_core/
│   ├── __init__.py          # 核心 API 匯出
│   ├── deps.py              # 環境參數與套件檢查（含 PyInstaller frozen 防護）
│   ├── ocr_engine.py        # RapidOCR 封裝、四向自動轉正、OpenCC 簡轉繁
│   ├── table_detector.py    # OpenCV 表格格線偵測與 Union-Find 合併儲存格還原
│   └── converters.py        # 15 項格式轉換與批量任務排程
├── universal_converter_gui_1.py  # 公務商用 OCR 表格還原版 GUI (11 合 1)
├── universal_converter_gui.py    # 家用 EPUB + OCR 旗艦版 GUI (15 合 1)
├── tests/
│   ├── test_converters.py   # 全格式轉檔與 OCR 表格還原整合測試
│   └── test_gui_smoke.py    # Tkinter 雙版本 GUI 啟動煙霧測試
├── requirements.txt
└── README.md
```

## 環境安裝與執行

```bash
pip install -r requirements.txt
```

執行 GUI：

```bash
# 公務商用 OCR 表格還原版
python universal_converter_gui_1.py

# 家用 EPUB + OCR 旗艦版
python universal_converter_gui.py
```

> **Office 轉 PDF（任務 10）說明**：
> - **Windows**：透過 `pywin32` 呼叫本機 Microsoft Office（Word / Excel / PowerPoint）。
> - **Linux / macOS**：自動改用 `libreoffice` / `soffice --headless --convert-to pdf`。

## 虛擬機測試

```bash
# Linux 無顯示環境可搭配 xvfb-run 執行包含 GUI 在內的完整測試
xvfb-run -a pytest -v tests/

# 或僅執行核心轉檔測試
pytest -v tests/test_converters.py
```

## Windows 打包為獨立 `.exe` (PyInstaller)

### 方式一：透過 GitHub Actions 自動雲端打包（推薦）

本專案已內建 [`.github/workflows/build-exe.yml`](.github/workflows/build-exe.yml)。每次推送更新至 `main` 分支（或於 GitHub 頁面手動觸發 **Build Windows EXE** workflow），會自動在 `windows-latest` 環境執行測試並編譯兩版 `.exe`，完成後可於該次 Action 執行的 **Artifacts** 下載：

- `公務檔案轉檔系統_OCR版.exe`（11 合 1 公務 OCR 表格還原版）
- `全方位轉檔中心_家用EPUB版.exe`（15 合 1 家用 EPUB + OCR 旗艦版）

### 方式二：在本機 Windows 一鍵打包

雙擊執行 [`build_exe.bat`](build_exe.bat)，或手動執行以下指令：

### 公務商用 OCR 表格還原版

```bat
pyinstaller -F -w -n "公務檔案轉檔系統_OCR版" ^
  --paths . ^
  --hidden-import cv2 ^
  --collect-all pillow_heif ^
  --collect-all pdf2docx ^
  --collect-all rapidocr ^
  --collect-all opencc ^
  --collect-data pymupdf ^
  --collect-submodules pymupdf ^
  --copy-metadata pymupdf ^
  universal_converter_gui_1.py
```

### 家用 EPUB + OCR 旗艦版

```bat
pyinstaller -F -w -n "全方位轉檔中心_家用EPUB版" ^
  --paths . ^
  --hidden-import cv2 ^
  --collect-all pillow_heif ^
  --collect-all pdf2docx ^
  --collect-all rapidocr ^
  --collect-all opencc ^
  --collect-data pymupdf ^
  --collect-submodules pymupdf ^
  --copy-metadata pymupdf ^
  universal_converter_gui.py
```
