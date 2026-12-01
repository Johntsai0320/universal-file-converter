import io
import os
import zipfile
from pathlib import Path

import docx
import openpyxl
import pymupdf
import pytest
from docx.enum.section import WD_ORIENT
from PIL import Image, ImageDraw, ImageFont
from pillow_heif import register_heif_opener

os.environ["UNIVERSAL_CONVERTER_NO_AUTOINSTALL"] = "1"

from converter_core import (  # noqa: E402
    OcrEngine,
    conv_epub_to_pdf,
    conv_pdf_to_docx,
    conv_pdf_to_excel,
    conv_pdf_to_txt,
    run_batch_task,
)

register_heif_opener()


def _find_cjk_font() -> str | None:
    candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    ]
    for path in candidates:
        if Path(path).exists():
            return path
    return None


def _make_scanned_table_pdf(
    pdf_path: Path,
    landscape: bool = True,
    rotate_90_cw: bool = False,
) -> None:
    """Create a raster-only PDF containing a table with a merged top header and Chinese text."""
    w, h = (1400, 900) if landscape else (900, 1300)
    img = Image.new("RGB", (w, h), "white")
    draw = ImageDraw.Draw(img)

    font_path = _find_cjk_font()
    if font_path:
        font_title = ImageFont.truetype(font_path, 34)
        font_cell = ImageFont.truetype(font_path, 26)
    else:
        font_title = ImageFont.load_default()
        font_cell = ImageFont.load_default()

    # Title outside table
    draw.text((120, 50), "2026 年度公務聯絡名冊", fill="black", font=font_title)

    # Table coordinates: 3 rows x 3 cols, row 0 merged across cols 0..2
    x0, y0, x1, y1 = 100, 150, w - 100, 540
    col_xs = [x0, x0 + (x1 - x0) // 3, x0 + 2 * (x1 - x0) // 3, x1]
    row_ys = [y0, y0 + 110, y0 + 250, y1]

    # Outer border
    draw.rectangle([x0, y0, x1, y1], outline="black", width=4)
    # Horizontal lines
    for ry in row_ys[1:-1]:
        draw.line([(x0, ry), (x1, ry)], fill="black", width=3)
    # Vertical lines ONLY for rows 1..2 (row 0 is horizontally merged!)
    for cx in col_xs[1:-1]:
        draw.line([(cx, row_ys[1]), (cx, y1)], fill="black", width=3)

    # Cell texts
    draw.text((x0 + 280, row_ys[0] + 35), "資訊安全聯絡人員總表", fill="black", font=font_cell)
    headers = ["單位名稱", "聯絡人姓名", "分機號碼"]
    for idx, text in enumerate(headers):
        draw.text((col_xs[idx] + 40, row_ys[1] + 45), text, fill="black", font=font_cell)

    values = ["資訊處", "王小明", "1234"]
    for idx, text in enumerate(values):
        draw.text((col_xs[idx] + 40, row_ys[2] + 45), text, fill="black", font=font_cell)

    if rotate_90_cw:
        img = img.transpose(Image.Transpose.ROTATE_270)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    doc = pymupdf.open()
    page = doc.new_page(width=img.width * 0.5, height=img.height * 0.5)
    page.insert_image(page.rect, stream=buf.getvalue())
    doc.save(pdf_path)
    doc.close()


def test_image_conversions_and_pdf_merge(tmp_path: Path):
    in_dir = tmp_path / "imgs_in"
    out_jpg = tmp_path / "out_jpg"
    out_png = tmp_path / "out_png"
    out_pdf_single = tmp_path / "out_pdf_single"
    out_pdf_merged = tmp_path / "out_pdf_merged"
    in_dir.mkdir()

    # Create RGBA PNG, RGB WEBP, and HEIC image
    im_rgba = Image.new("RGBA", (120, 80), (20, 120, 220, 180))
    im_rgba.save(in_dir / "alpha.png")

    im_webp = Image.new("RGB", (100, 100), (200, 40, 40))
    im_webp.save(in_dir / "photo.webp")

    im_heic = Image.new("RGB", (90, 60), (40, 180, 90))
    im_heic.save(in_dir / "iphone_pic.heic", format="HEIF")

    # Task 1: -> JPG
    ok, total = run_batch_task(1, in_dir, out_jpg, quality=90)
    assert (ok, total) == (3, 3)
    assert (out_jpg / "alpha.jpg").exists()
    assert (out_jpg / "photo.jpg").exists()
    assert (out_jpg / "iphone_pic.jpg").exists()

    # Task 2: -> PNG
    ok, total = run_batch_task(2, in_dir, out_png)
    assert (ok, total) == (2, 2)
    assert (out_png / "photo.png").exists()
    assert (out_png / "iphone_pic.png").exists()

    # Task 3: -> Individual PDFs
    ok, total = run_batch_task(3, in_dir, out_pdf_single)
    assert (ok, total) == (3, 3)
    assert (out_pdf_single / "alpha.pdf").exists()

    # Task 4: -> Merged PDF
    ok, total = run_batch_task(4, in_dir, out_pdf_merged)
    assert (ok, total) == (3, 3)
    merged_pdf = out_pdf_merged / "merged_images.pdf"
    assert merged_pdf.exists()
    with pymupdf.open(merged_pdf) as doc:
        assert len(doc) == 3


def test_pdf_to_images_and_merge_pdfs(tmp_path: Path):
    in_dir = tmp_path / "pdfs_in"
    out_jpg = tmp_path / "pdf_jpg"
    out_png = tmp_path / "pdf_png"
    out_merged = tmp_path / "pdf_merged"
    in_dir.mkdir()

    for name, pages in [("doc1.pdf", 2), ("doc2.pdf", 1)]:
        d = pymupdf.open()
        for p in range(pages):
            pg = d.new_page()
            pg.insert_text((72, 72), f"{name} page {p + 1}")
        d.save(in_dir / name)
        d.close()

    # Task 5: PDF -> JPG
    ok, total = run_batch_task(5, in_dir, out_jpg, quality=80)
    assert (ok, total) == (2, 2)
    assert (out_jpg / "doc1_p001.jpg").exists()
    assert (out_jpg / "doc1_p002.jpg").exists()
    assert (out_jpg / "doc2_p001.jpg").exists()

    # Task 6: PDF -> PNG
    ok, total = run_batch_task(6, in_dir, out_png, quality=80)
    assert (ok, total) == (2, 2)
    assert (out_png / "doc1_p001.png").exists()

    # Task 11: Merge PDFs
    ok, total = run_batch_task(11, in_dir, out_merged)
    assert (ok, total) == (2, 2)
    merged = out_merged / "merged_documents.pdf"
    assert merged.exists()
    with pymupdf.open(merged) as d:
        assert len(d) == 3


def test_digital_pdf_to_docx_excel_txt(tmp_path: Path):
    in_dir = tmp_path / "digital_in"
    out_dir = tmp_path / "digital_out"
    in_dir.mkdir()
    out_dir.mkdir()

    # Digital PDF with text
    pdf_file = in_dir / "report.pdf"
    d = pymupdf.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "Annual Security Report 2026\nDepartment: IT Division\nStatus: Passed")
    d.save(pdf_file)
    d.close()

    # Empty PDF to verify Excel fallback never triggers "At least one sheet must be visible"
    empty_pdf = in_dir / "blank.pdf"
    d_empty = pymupdf.open()
    d_empty.new_page()
    d_empty.save(empty_pdf)
    d_empty.close()

    # Task 7 (digital)
    res_docx = conv_pdf_to_docx(pdf_file, out_dir, use_ocr=True)
    assert res_docx == "report.docx"
    assert (out_dir / "report.docx").exists()

    # Task 8 (Excel fallback on borderless text + blank PDF)
    res_xlsx = conv_pdf_to_excel(pdf_file, out_dir, use_ocr=False)
    assert "report.xlsx" in res_xlsx
    wb = openpyxl.load_workbook(out_dir / "report.xlsx")
    assert len(wb.sheetnames) >= 1

    res_blank = conv_pdf_to_excel(empty_pdf, out_dir, use_ocr=False)
    assert "blank.xlsx" in res_blank
    wb_blank = openpyxl.load_workbook(out_dir / "blank.xlsx")
    assert wb_blank.sheetnames == ["名冊與文字內容"]

    # Task 9 (TXT)
    res_txt = conv_pdf_to_txt(pdf_file, out_dir, use_ocr=False)
    assert res_txt == "report.txt"
    assert "Annual Security Report 2026" in (out_dir / "report.txt").read_text(encoding="utf-8")


@pytest.mark.parametrize("rotate_90_cw", [False, True])
def test_scanned_landscape_table_ocr_to_docx_excel_txt(tmp_path: Path, rotate_90_cw: bool):
    pdf_path = tmp_path / ("rotated_scan.pdf" if rotate_90_cw else "landscape_scan.pdf")
    out_dir = tmp_path / "ocr_out"
    out_dir.mkdir()
    _make_scanned_table_pdf(pdf_path, landscape=True, rotate_90_cw=rotate_90_cw)

    engine = OcrEngine()
    logs: list[str] = []

    # PDF -> Word (OCR + Landscape + OpenCV Table + Merged Cell)
    res_docx = conv_pdf_to_docx(pdf_path, out_dir, use_ocr=True, ocr_engine=engine, log_cb=logs.append)
    assert "OCR 重建" in res_docx
    docx_file = out_dir / f"{pdf_path.stem}.docx"
    assert docx_file.exists()

    doc = docx.Document(docx_file)
    assert doc.sections[0].orientation == WD_ORIENT.LANDSCAPE
    assert len(doc.tables) >= 1
    tbl = doc.tables[0]
    assert len(tbl.rows) == 3
    assert len(tbl.columns) == 3
    # Verify merged header cell (col 0 and col 1 share same _tc element)
    assert tbl.cell(0, 0)._tc is tbl.cell(0, 1)._tc
    all_text = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        c.text for row in tbl.rows for c in row.cells
    )
    assert any(kw in all_text for kw in ("聯絡", "資訊", "王小明", "1234"))

    # PDF -> Excel (OCR Table)
    res_xlsx = conv_pdf_to_excel(pdf_path, out_dir, use_ocr=True, ocr_engine=engine, log_cb=logs.append)
    assert "OCR" in res_xlsx
    wb = openpyxl.load_workbook(out_dir / f"{pdf_path.stem}.xlsx")
    assert len(wb.sheetnames) >= 1

    # PDF -> TXT (OCR)
    res_txt = conv_pdf_to_txt(pdf_path, out_dir, use_ocr=True, ocr_engine=engine, log_cb=logs.append)
    assert res_txt == f"{pdf_path.stem}.txt"
    txt_content = (out_dir / f"{pdf_path.stem}.txt").read_text(encoding="utf-8")
    assert len(txt_content.strip()) > 0


def test_epub_workflows_tasks_12_to_15(tmp_path: Path):
    txt_in = tmp_path / "txt_in"
    epub_out = tmp_path / "epub_out"
    comic_in = tmp_path / "comic_in"
    comic_out = tmp_path / "comic_out"
    pdf_in = tmp_path / "pdf_in"
    pdf_from_epub = tmp_path / "pdf_from_epub"
    for d in (txt_in, epub_out, comic_in, comic_out, pdf_in, pdf_from_epub):
        d.mkdir()

    # Task 14: TXT -> EPUB (UTF-8 chapters + Big5 encoding)
    novel_utf8 = txt_in / "novel_utf8.txt"
    novel_utf8.write_text(
        "這是一段簡介。\n\n第1章 啟程\n主角踏上旅程。\n\n第2章 冒險\n遇見夥伴。\n",
        encoding="utf-8",
    )
    novel_big5 = txt_in / "novel_big5.txt"
    novel_big5.write_bytes("沒有章節標題的短篇故事內容測試。".encode("big5"))

    ok, total = run_batch_task(14, txt_in, epub_out)
    assert (ok, total) == (2, 2)
    epub_file = epub_out / "novel_utf8.epub"
    assert epub_file.exists()
    with zipfile.ZipFile(epub_file, "r") as zf:
        names = zf.namelist()
        assert "mimetype" in names
        assert "META-INF/container.xml" in names
        assert "OEBPS/content.opf" in names
        assert "OEBPS/toc.ncx" in names
        assert "OEBPS/chap_0001.xhtml" in names

    # Task 12: EPUB -> PDF
    pdf_name = conv_epub_to_pdf(epub_file, pdf_from_epub)
    assert pdf_name == "novel_utf8.pdf"
    assert (pdf_from_epub / "novel_utf8.pdf").exists()

    # Task 13: PDF -> EPUB (both text page and blank/image page)
    pdf_src = pdf_in / "book.pdf"
    d = pymupdf.open()
    pg1 = d.new_page()
    pg1.insert_text((72, 72), "Chapter One Content Here For Testing EPUB Export")
    d.new_page()  # image-fallback page
    d.save(pdf_src)
    d.close()

    ok, total = run_batch_task(13, pdf_in, epub_out, use_ocr=False)
    assert (ok, total) == (1, 1)
    assert (epub_out / "book.epub").exists()

    # Task 15: Images -> Comic EPUB
    Image.new("RGB", (80, 120), (10, 20, 30)).save(comic_in / "001.jpg")
    Image.new("RGBA", (80, 120), (40, 50, 60, 255)).save(comic_in / "002.png")
    ok, total = run_batch_task(15, comic_in, comic_out)
    assert (ok, total) == (2, 2)
    comic_epub = comic_out / f"{comic_in.name}_漫畫集.epub"
    assert comic_epub.exists()
    with zipfile.ZipFile(comic_epub, "r") as zf:
        assert "OEBPS/image_0001.jpg" in zf.namelist()
        assert "OEBPS/image_0002.png" in zf.namelist()
