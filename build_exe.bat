@echo off
chcp 65001 >nul
echo ===================================================
echo  Universal File Converter - Windows EXE 打包腳本
echo ===================================================

python -m pip install --upgrade pip pyinstaller
python -m pip install -r requirements.txt

echo [1/3] 預先下載並快取 RapidOCR 模型（讓單檔 EXE 支援離線 OCR）...
python -c "from rapidocr import RapidOCR; RapidOCR()"

echo [2/3] 打包「公務檔案轉檔系統_OCR版.exe」...
python -m PyInstaller -F -w -n "公務檔案轉檔系統_OCR版" ^
  --paths . ^
  --hidden-import converter_core ^
  --hidden-import cv2 ^
  --collect-all pillow_heif ^
  --collect-all pdf2docx ^
  --collect-all rapidocr ^
  --collect-all onnxruntime ^
  --collect-all opencc ^
  --collect-data pymupdf ^
  --collect-submodules pymupdf ^
  --copy-metadata pymupdf ^
  universal_converter_gui_1.py

echo [3/3] 打包「全方位轉檔中心_家用EPUB版.exe」...
python -m PyInstaller -F -w -n "全方位轉檔中心_家用EPUB版" ^
  --paths . ^
  --hidden-import converter_core ^
  --hidden-import cv2 ^
  --collect-all pillow_heif ^
  --collect-all pdf2docx ^
  --collect-all rapidocr ^
  --collect-all onnxruntime ^
  --collect-all opencc ^
  --collect-data pymupdf ^
  --collect-submodules pymupdf ^
  --copy-metadata pymupdf ^
  universal_converter_gui.py

echo.
echo 打包完成！輸出檔案位於 dist\ 資料夾：
dir /b dist\*.exe
pause
