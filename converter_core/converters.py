"""All 15 format conversion workflows decoupled from GUI widgets."""

import html
import io
import re
import shutil
import subprocess
import sys
import uuid
import zipfile
from pathlib import Path
from typing import Callable, Optional

import docx
import pymupdf
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt
from PIL import Image, ImageOps
from pillow_heif import register_heif_opener

from .ocr_engine import LogCallback, OcrEngine, group_ocr_lines, pil_to_png_bytes
from .table_detector import analyze_page_with_ocr

register_heif_opener()

IMAGE_EXTENSIONS = {".heic", ".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff"}
OFFICE_EXTENSIONS = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx"}

ProgressCallback = Optional[Callable[[int, int, str], None]]


def _emit(log_cb: LogCallback, message: str) -> None:
    if log_cb is not None:
        log_cb(message)


def _progress(progress_cb: ProgressCallback, current: int, total: int, filename: str) -> None:
    if progress_cb is not None:
        progress_cb(current, total, filename)


def prepare_img(path: Path) -> Image.Image:
    img = Image.open(path)
    return ImageOps.exif_transpose(img)


def _ensure_rgb_or_l(im: Image.Image) -> Image.Image:
    if im.mode not in ("RGB", "L"):
        return im.convert("RGB")
    return im


def _set_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_run_font(run, font_name: str = "標楷體", size_pt: float = 9.5) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), font_name)


def run_ocr_on_page(page, ocr_engine: OcrEngine, log_cb: LogCallback = None) -> str:
    """Run 4-way orientation detection and return OCR text ordered top-to-bottom (skip table detection)."""
    try:
        _, boxes, txts = ocr_engine.auto_orient_and_ocr(page, log_cb=log_cb)
        items = []
        for b, t in zip(boxes, txts):
            clean_t = t.strip()
            if not clean_t:
                continue
            xs = [p[0] for p in b]
            ys = [p[1] for p in b]
            items.append(((min(ys) + max(ys)) / 2.0, min(xs), clean_t))
        return "\n".join(group_ocr_lines(items, y_tol=18))
    except Exception as e:
        _emit(log_cb, f"[OCR 頁面辨識異常] {e}")
        return ""


def conv_img(f: Path, out_dir: Path, ext: str, fmt: str, quality: int) -> str:
    im = prepare_img(f)
    exif = im.info.get("exif")
    if fmt == "JPEG":
        im = _ensure_rgb_or_l(im)
    target = out_dir / f"{f.stem}{ext}"
    if fmt == "JPEG" and exif:
        im.save(target, fmt, quality=quality, exif=exif)
    elif fmt == "JPEG":
        im.save(target, fmt, quality=quality)
    else:
        im.save(target, fmt)
    im.close()
    return target.name


def conv_img_to_pdf(f: Path, out_dir: Path) -> str:
    im = prepare_img(f)
    im = _ensure_rgb_or_l(im)
    target = out_dir / f"{f.stem}.pdf"
    im.save(target, "PDF", resolution=100.0)
    im.close()
    return target.name


def merge_images_to_pdf(
    files,
    out_dir: Path,
    log_cb: LogCallback = None,
    progress_cb: ProgressCallback = None,
) -> tuple[int, Optional[Path]]:
    imgs = []
    for idx, f in enumerate(files, 1):
        try:
            im = _ensure_rgb_or_l(prepare_img(f))
            imgs.append(im)
            _emit(log_cb, f"[載入圖片] {f.name}")
        except Exception as e:
            _emit(log_cb, f"[失敗] {f.name}: {e}")
        _progress(progress_cb, idx, len(files), f.name)

    if not imgs:
        return 0, None

    out_file = out_dir / "merged_images.pdf"
    imgs[0].save(out_file, "PDF", resolution=100.0, save_all=True, append_images=imgs[1:])
    for im in imgs:
        im.close()
    _emit(log_cb, f"=== 成功合併至 {out_file.name} ===")
    return len(imgs), out_file


def conv_pdf_to_img(f: Path, out_dir: Path, ext: str, quality: int) -> str:
    doc = pymupdf.open(f)
    zoom = max(1.0, (quality / 100.0) * 2.5)
    mat = pymupdf.Matrix(zoom, zoom)
    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        target = out_dir / f"{f.stem}_p{page_num + 1:03d}.{ext}"
        pix.save(str(target))
    count = len(doc)
    doc.close()
    return f"共輸出 {count} 張 .{ext} 圖片"


def _apply_section_orientation(section, is_landscape: bool) -> None:
    target_orient = WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
    if section.orientation != target_orient:
        section.orientation = target_orient
        section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)


def conv_pdf_to_docx(
    f: Path,
    out_dir: Path,
    use_ocr: bool = True,
    ocr_engine: Optional[OcrEngine] = None,
    log_cb: LogCallback = None,
) -> str:
    target = out_dir / f"{f.stem}.docx"
    pdf_doc = pymupdf.open(f)
    total_text_len = sum(len(page.get_text("text").strip()) for page in pdf_doc)

    if use_ocr and total_text_len < 50:
        engine = ocr_engine or OcrEngine()
        doc_obj = docx.Document()
        ocr_char_count = 0
        total_tables_built = 0
        prev_is_landscape = None

        for page_idx, page in enumerate(pdf_doc, 1):
            _emit(log_cb, f"  -> 正在進行第 {page_idx}/{len(pdf_doc)} 頁繁中 OCR 與表格結構解析...")
            oriented_img, is_landscape, tables, outside_items = analyze_page_with_ocr(
                page, engine, log_cb=log_cb
            )

            if page_idx == 1:
                section = doc_obj.sections[0]
                _apply_section_orientation(section, is_landscape)
            elif is_landscape != prev_is_landscape:
                section = doc_obj.add_section(WD_SECTION.NEW_PAGE)
                _apply_section_orientation(section, is_landscape)
            else:
                section = doc_obj.sections[-1]
                doc_obj.add_page_break()

            prev_is_landscape = is_landscape
            avail_width = int(section.page_width - section.left_margin - section.right_margin)

            has_any_text = bool(outside_items) or any(bool(t["cell_items"]) for t in tables)
            if not has_any_text:
                img_stream = io.BytesIO(pil_to_png_bytes(oriented_img))
                doc_obj.add_picture(img_stream, width=Inches(9.5 if is_landscape else 6.0))
                continue

            if tables:
                _emit(
                    log_cb,
                    f"  -> 第 {page_idx} 頁偵測到 {len(tables)} 個表格，正在重建 Word 表格與合併儲存格...",
                )
                prev_y = -1e9
                for tbl in tables:
                    _, ty0, _, ty1 = tbl["bbox"]

                    above = [it for it in outside_items if prev_y <= it[0] < ty0]
                    for line in group_ocr_lines(above, y_tol=18):
                        p = doc_obj.add_paragraph()
                        p.paragraph_format.space_before = Pt(2)
                        p.paragraph_format.space_after = Pt(2)
                        run = p.add_run(line)
                        _set_run_font(run, "標楷體", 11)
                        ocr_char_count += len(line)

                    n_rows, n_cols = tbl["n_rows"], tbl["n_cols"]
                    w_table = doc_obj.add_table(rows=n_rows, cols=n_cols)
                    w_table.autofit = False
                    _set_table_borders(w_table)

                    abs_x = tbl["abs_x"]
                    total_px = max(1, abs_x[-1] - abs_x[0])
                    col_widths = [
                        int(avail_width * (abs_x[c + 1] - abs_x[c]) / total_px) for c in range(n_cols)
                    ]

                    for row in w_table.rows:
                        for c_idx, cell in enumerate(row.cells):
                            cell.width = col_widths[c_idx]

                    for r_min, c_min, r_max, c_max in tbl["merges"]:
                        w_table.cell(r_min, c_min).merge(w_table.cell(r_max, c_max))

                    for (r_min, c_min), items in tbl["cell_items"].items():
                        cell_lines = group_ocr_lines(items, y_tol=12)
                        cell_text = "\n".join(cell_lines)
                        cell = w_table.cell(r_min, c_min)
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_before = Pt(1)
                        p.paragraph_format.space_after = Pt(1)
                        run = p.add_run(cell_text)
                        _set_run_font(run, "標楷體", 9.0)
                        ocr_char_count += len(cell_text)

                    total_tables_built += 1
                    prev_y = ty1

                below = [it for it in outside_items if it[0] >= prev_y]
                for line in group_ocr_lines(below, y_tol=18):
                    p = doc_obj.add_paragraph()
                    p.paragraph_format.space_before = Pt(3)
                    p.paragraph_format.space_after = Pt(2)
                    run = p.add_run(line)
                    _set_run_font(run, "標楷體", 10)
                    ocr_char_count += len(line)
            else:
                for line in group_ocr_lines(outside_items, y_tol=18):
                    p = doc_obj.add_paragraph()
                    run = p.add_run(line)
                    _set_run_font(run, "標楷體", 11)
                    ocr_char_count += len(line)

        pdf_doc.close()
        doc_obj.save(str(target))
        return f"{target.name} (OCR 重建 {total_tables_built} 個表格，共 {ocr_char_count} 字)"

    pdf_doc.close()
    from pdf2docx import Converter

    cv = Converter(str(f))
    cv.convert(str(target))
    cv.close()
    return target.name


def conv_pdf_to_excel(
    f: Path,
    out_dir: Path,
    use_ocr: bool = True,
    ocr_engine: Optional[OcrEngine] = None,
    log_cb: LogCallback = None,
) -> str:
    import openpyxl

    doc = pymupdf.open(f)
    target = out_dir / f"{f.stem}.xlsx"
    table_count = 0
    wb = openpyxl.Workbook()
    default_ws = wb.active

    def _add_sheet(title: str):
        nonlocal default_ws
        if default_ws is not None:
            ws = default_ws
            ws.title = title
            default_ws = None
            return ws
        return wb.create_sheet(title=title)

    try:
        for page_num in range(len(doc)):
            page = doc[page_num]
            tabs = page.find_tables()
            if tabs and tabs.tables:
                for idx, tab in enumerate(tabs.tables):
                    extracted = tab.extract()
                    if extracted:
                        sheet_name = f"P{page_num + 1}_表格{idx + 1}"[:31]
                        ws = _add_sheet(sheet_name)
                        for row in extracted:
                            ws.append(["" if c is None else c for c in row])
                        table_count += 1

        if table_count == 0:
            engine = ocr_engine or OcrEngine()
            rows = []
            ocr_tables_written = 0
            for page_num in range(len(doc)):
                page = doc[page_num]
                blocks = page.get_text("blocks")
                raw_text = page.get_text("text").strip()

                if use_ocr and len(raw_text) < 20:
                    _emit(log_cb, f"  -> 正在進行第 {page_num + 1} 頁表格 OCR 辨識...")
                    _, _, ocr_tables, outside_items = analyze_page_with_ocr(
                        page, engine, log_cb=log_cb
                    )
                    if ocr_tables:
                        for t_idx, tbl in enumerate(ocr_tables, 1):
                            grid = [["" for _ in range(tbl["n_cols"])] for _ in range(tbl["n_rows"])]
                            for (r_min, c_min), items in tbl["cell_items"].items():
                                grid[r_min][c_min] = "\n".join(group_ocr_lines(items, y_tol=12))
                            sheet_name = f"P{page_num + 1}_OCR表{t_idx}"[:31]
                            ws = _add_sheet(sheet_name)
                            for row in grid:
                                ws.append(row)
                            for r_min, c_min, r_max, c_max in tbl["merges"]:
                                ws.merge_cells(
                                    start_row=r_min + 1,
                                    start_column=c_min + 1,
                                    end_row=r_max + 1,
                                    end_column=c_max + 1,
                                )
                            ocr_tables_written += 1
                    else:
                        for line in group_ocr_lines(outside_items, y_tol=18):
                            cols_split = [c.strip() for c in line.split("  ") if c.strip()]
                            rows.append([f"第{page_num + 1}頁(OCR)"] + cols_split)
                else:
                    blocks = sorted(blocks, key=lambda b: (round(b[1] / 12) * 12, b[0]))
                    current_y = None
                    current_row = []
                    for b in blocks:
                        text = b[4].strip()
                        if not text:
                            continue
                        y_pos = round(b[1] / 12) * 12
                        if current_y is None or abs(y_pos - current_y) <= 12:
                            current_row.append(text.replace("\n", " "))
                            current_y = y_pos
                        else:
                            if current_row:
                                rows.append([f"第{page_num + 1}頁"] + current_row)
                            current_row = [text.replace("\n", " ")]
                            current_y = y_pos
                    if current_row:
                        rows.append([f"第{page_num + 1}頁"] + current_row)

            if ocr_tables_written > 0:
                table_count = f"OCR 還原 {ocr_tables_written} 個表格"
            else:
                ws = _add_sheet("名冊與文字內容")
                if rows:
                    max_cols = max(len(r) for r in rows)
                    ws.append(["頁碼"] + [f"欄位_{i}" for i in range(1, max_cols)])
                    for r in rows:
                        ws.append(r + [""] * (max_cols - len(r)))
                else:
                    ws.append(["狀態說明"])
                    ws.append(["此 PDF 檔案無文字內容"])
                table_count = "OCR/文字排版還原"

        wb.save(target)
    except Exception:
        doc.close()
        raise

    doc.close()
    return f"{target.name} ({table_count})"


def conv_pdf_to_txt(
    f: Path,
    out_dir: Path,
    use_ocr: bool = True,
    ocr_engine: Optional[OcrEngine] = None,
    log_cb: LogCallback = None,
) -> str:
    doc = pymupdf.open(f)
    target = out_dir / f"{f.stem}.txt"
    engine = ocr_engine or OcrEngine()
    text_list = []

    for idx, page in enumerate(doc, 1):
        page_text = page.get_text()
        if use_ocr and len(page_text.strip()) < 20:
            _emit(log_cb, f"  -> 正在進行第 {idx}/{len(doc)} 頁繁中 OCR 辨識...")
            page_text = run_ocr_on_page(page, engine, log_cb=log_cb)
        text_list.append(page_text)

    doc.close()
    target.write_text("\n--- 換頁 ---\n".join(text_list), encoding="utf-8")
    return target.name


OFFICE_CONVERT_TIMEOUT_SECONDS = 120
_MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


def conv_office_to_pdf(f: Path, out_dir: Path) -> str:
    ext = f.suffix.lower()
    target = out_dir / f"{f.stem}.pdf"
    src = str(f.resolve())
    dst = str(target.resolve())

    if sys.platform == "win32":
        try:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            try:
                if ext in (".doc", ".docx"):
                    app = win32com.client.DispatchEx("Word.Application")
                    doc = None
                    try:
                        app.Visible = False
                        app.DisplayAlerts = 0
                        app.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
                        doc = app.Documents.Open(
                            src,
                            ConfirmConversions=False,
                            ReadOnly=True,
                            AddToRecentFiles=False,
                        )
                        doc.SaveAs(dst, FileFormat=17)
                    finally:
                        if doc is not None:
                            doc.Close(SaveChanges=False)
                        app.Quit()
                elif ext in (".xls", ".xlsx"):
                    app = win32com.client.DispatchEx("Excel.Application")
                    wb = None
                    try:
                        app.Visible = False
                        app.DisplayAlerts = False
                        app.AskToUpdateLinks = False
                        app.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
                        wb = app.Workbooks.Open(src, UpdateLinks=0, ReadOnly=True)
                        wb.ExportAsFixedFormat(0, dst)
                    finally:
                        if wb is not None:
                            wb.Close(False)
                        app.Quit()
                elif ext in (".ppt", ".pptx"):
                    app = win32com.client.DispatchEx("PowerPoint.Application")
                    pres = None
                    try:
                        app.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
                        pres = app.Presentations.Open(
                            src,
                            ReadOnly=True,
                            Untitled=False,
                            WithWindow=False,
                        )
                        pres.SaveAs(dst, 32)
                    finally:
                        if pres is not None:
                            pres.Close()
                        app.Quit()
                return target.name
            finally:
                pythoncom.CoUninitialize()
        except ImportError:
            pass

    soffice = shutil.which("libreoffice") or shutil.which("soffice")
    if soffice:
        try:
            subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--norestore",
                    "--nofirststartwizard",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(out_dir.resolve()),
                    src,
                ],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=OFFICE_CONVERT_TIMEOUT_SECONDS,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(
                f"LibreOffice 轉檔逾時（超過 {OFFICE_CONVERT_TIMEOUT_SECONDS} 秒）：{f.name}"
            ) from exc
        if target.exists():
            return target.name

    raise RuntimeError(
        "無法轉換 Office 文件：Windows 需安裝 Microsoft Office 與 pywin32，Linux/macOS 需安裝 LibreOffice (soffice)。"
    )


def merge_pdfs(
    files,
    out_dir: Path,
    log_cb: LogCallback = None,
    progress_cb: ProgressCallback = None,
) -> tuple[int, Path]:
    merged_doc = pymupdf.open()
    ok = 0
    for idx, f in enumerate(files, 1):
        try:
            with pymupdf.open(f) as doc:
                merged_doc.insert_pdf(doc)
            ok += 1
            _emit(log_cb, f"[已加入] {f.name}")
        except Exception as e:
            _emit(log_cb, f"[失敗] {f.name}: {e}")
        _progress(progress_cb, idx, len(files), f.name)

    out_file = out_dir / "merged_documents.pdf"
    merged_doc.save(out_file)
    merged_doc.close()
    _emit(log_cb, f"=== 成功合併 {ok} 個 PDF 至 {out_file.name} ===")
    return ok, out_file


def conv_epub_to_pdf(f: Path, out_dir: Path) -> str:
    target = out_dir / f"{f.stem}.pdf"
    doc = pymupdf.open(f)
    pdfbytes = doc.convert_to_pdf()
    doc.close()
    with pymupdf.open("pdf", pdfbytes) as pdf:
        pdf.save(target)
    return target.name


def _write_epub_package(
    zf: zipfile.ZipFile,
    book_title: str,
    book_uuid: str,
    manifest_items: list[str],
    spine_items: list[str],
    nav_points: list[str],
) -> None:
    opf_str = f'''<?xml version="1.0" encoding="utf-8"?>
<package xmlns="http://www.idpf.org/2007/opf" unique-identifier="BookId" version="2.0">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:title>{book_title}</dc:title>
    <dc:language>zh-TW</dc:language>
    <dc:identifier id="BookId">urn:uuid:{book_uuid}</dc:identifier>
  </metadata>
  <manifest>
    <item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>
    {''.join(manifest_items)}
  </manifest>
  <spine toc="ncx">
    {''.join(spine_items)}
  </spine>
</package>'''
    zf.writestr("OEBPS/content.opf", opf_str)

    ncx_str = f'''<?xml version="1.0" encoding="utf-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
  <head><meta name="dtb:uid" content="urn:uuid:{book_uuid}"/></head>
  <docTitle><text>{book_title}</text></docTitle>
  <navMap>{''.join(nav_points)}</navMap>
</ncx>'''
    zf.writestr("OEBPS/toc.ncx", ncx_str)


_CONTAINER_XML = '''<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>
  </rootfiles>
</container>'''


def conv_pdf_to_epub(
    f: Path,
    out_dir: Path,
    use_ocr: bool = True,
    ocr_engine: Optional[OcrEngine] = None,
    log_cb: LogCallback = None,
) -> str:
    target = out_dir / f"{f.stem}.epub"
    doc = pymupdf.open(f)
    engine = ocr_engine or OcrEngine()
    book_title = html.escape(f.stem)
    book_uuid = str(uuid.uuid4())

    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", _CONTAINER_XML)

        manifest_items, spine_items, nav_points = [], [], []

        for idx, page in enumerate(doc, 1):
            page_id = f"page_{idx:04d}"
            xhtml_name = f"{page_id}.xhtml"
            text = page.get_text("text").strip()

            if use_ocr and len(text) < 20:
                _emit(log_cb, f"  -> 正在進行第 {idx}/{len(doc)} 頁 OCR 辨識...")
                ocr_text = run_ocr_on_page(page, engine, log_cb=log_cb)
                if ocr_text:
                    text = ocr_text

            if text:
                paras = "".join(
                    f"<p>{html.escape(line)}</p>" for line in text.splitlines() if line.strip()
                )
                body_content = f"<h2>第 {idx} 頁</h2>\n{paras}"
            else:
                pix = page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False)
                img_name = f"img_{idx:04d}.jpg"
                zf.writestr(f"OEBPS/{img_name}", pix.tobytes("jpeg"), compress_type=zipfile.ZIP_STORED)
                manifest_items.append(
                    f'<item id="img_{idx:04d}" href="{img_name}" media-type="image/jpeg"/>'
                )
                body_content = (
                    f'<div><img src="{img_name}" alt="Page {idx}" '
                    f'style="max-width:100%;height:auto;"/></div>'
                )

            xhtml_str = f'''<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" lang="zh-TW">
<head><title>第 {idx} 頁</title><meta charset="utf-8"/></head>
<body>{body_content}</body>
</html>'''
            zf.writestr(f"OEBPS/{xhtml_name}", xhtml_str)
            manifest_items.append(
                f'<item id="{page_id}" href="{xhtml_name}" media-type="application/xhtml+xml"/>'
            )
            spine_items.append(f'<itemref idref="{page_id}"/>')
            nav_points.append(
                f'<navPoint id="nav_{idx}" playOrder="{idx}"><navLabel><text>第 {idx} 頁</text></navLabel><content src="{xhtml_name}"/></navPoint>'
            )

        _write_epub_package(zf, book_title, book_uuid, manifest_items, spine_items, nav_points)

    page_count = len(doc)
    doc.close()
    return f"{target.name} (共 {page_count} 頁章節)"


def conv_txt_to_epub(f: Path, out_dir: Path) -> str:
    target = out_dir / f"{f.stem}.epub"
    book_title = html.escape(f.stem)
    book_uuid = str(uuid.uuid4())

    try:
        raw_text = f.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        raw_text = f.read_text(encoding="big5", errors="ignore")

    pattern = re.compile(
        r"^\s*(第[0-9一二三四五六七八九十百千]+[章回節卷].*|Chapter\s+\d+.*)", re.MULTILINE
    )
    splits = pattern.split(raw_text)

    chapters = []
    if len(splits) > 1:
        intro = splits[0].strip()
        if intro:
            chapters.append(("序言 / 簡介", intro))
        for i in range(1, len(splits), 2):
            title = splits[i].strip()
            content = splits[i + 1].strip() if i + 1 < len(splits) else ""
            chapters.append((title, content))
    else:
        chunk_size = 3000
        chunks = [raw_text[i : i + chunk_size] for i in range(0, len(raw_text), chunk_size)] or [""]
        for idx, chunk in enumerate(chunks, 1):
            chapters.append((f"第 {idx} 部分", chunk))

    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", _CONTAINER_XML)

        manifest_items, spine_items, nav_points = [], [], []

        for idx, (ch_title, ch_content) in enumerate(chapters, 1):
            ch_id = f"chap_{idx:04d}"
            xhtml_name = f"{ch_id}.xhtml"
            paragraphs = "".join(
                f"<p>{html.escape(p)}</p>" for p in ch_content.splitlines() if p.strip()
            )
            body_content = f"<h2>{html.escape(ch_title)}</h2>\n{paragraphs}"

            xhtml_str = f'''<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" lang="zh-TW">
<head><title>{html.escape(ch_title)}</title><meta charset="utf-8"/></head>
<body>{body_content}</body>
</html>'''
            zf.writestr(f"OEBPS/{xhtml_name}", xhtml_str)
            manifest_items.append(
                f'<item id="{ch_id}" href="{xhtml_name}" media-type="application/xhtml+xml"/>'
            )
            spine_items.append(f'<itemref idref="{ch_id}"/>')
            nav_points.append(
                f'<navPoint id="nav_{idx}" playOrder="{idx}"><navLabel><text>{html.escape(ch_title)}</text></navLabel><content src="{xhtml_name}"/></navPoint>'
            )

        _write_epub_package(zf, book_title, book_uuid, manifest_items, spine_items, nav_points)

    return f"{target.name} (共切分 {len(chapters)} 個章節)"


def conv_images_to_epub(
    files,
    target: Path,
    log_cb: LogCallback = None,
    progress_cb: ProgressCallback = None,
) -> int:
    book_title = html.escape(target.stem)
    book_uuid = str(uuid.uuid4())
    added = 0

    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", _CONTAINER_XML)

        manifest_items, spine_items, nav_points = [], [], []

        for idx, f in enumerate(files, 1):
            page_id = f"img_page_{idx:04d}"
            xhtml_name = f"{page_id}.xhtml"
            img_ext = f.suffix.lower()
            media_type = "image/jpeg" if img_ext in (".jpg", ".jpeg", ".heic") else "image/png"
            img_filename = f"image_{idx:04d}{'.jpg' if media_type == 'image/jpeg' else '.png'}"

            try:
                passthrough = False
                if img_ext in (".jpg", ".jpeg", ".png"):
                    with Image.open(f) as probe:
                        orient = probe.getexif().get(274, 1) if img_ext in (".jpg", ".jpeg") else 1
                        if orient == 1:
                            zf.writestr(f"OEBPS/{img_filename}", f.read_bytes(), compress_type=zipfile.ZIP_STORED)
                            passthrough = True
                if not passthrough:
                    im = prepare_img(f)
                    if media_type == "image/jpeg":
                        im = _ensure_rgb_or_l(im)

                    img_byte_arr = io.BytesIO()
                    im.save(
                        img_byte_arr,
                        format="JPEG" if media_type == "image/jpeg" else "PNG",
                        quality=90,
                    )
                    zf.writestr(f"OEBPS/{img_filename}", img_byte_arr.getvalue(), compress_type=zipfile.ZIP_STORED)
                    im.close()
                added += 1
                _emit(log_cb, f"[打包漫畫] {f.name}")
            except Exception as e:
                _emit(log_cb, f"[略過] {f.name}: {e}")
                _progress(progress_cb, idx, len(files), f.name)
                continue

            manifest_items.append(
                f'<item id="img_{idx:04d}" href="{img_filename}" media-type="{media_type}"/>'
            )
            body_content = (
                f'<div style="text-align:center;"><img src="{img_filename}" alt="Page {idx}" '
                f'style="max-width:100%;max-height:100%;"/></div>'
            )
            xhtml_str = f'''<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" lang="zh-TW">
<head><title>第 {idx} 頁</title><meta charset="utf-8"/></head>
<body style="margin:0;padding:0;background-color:black;text-align:center;">{body_content}</body>
</html>'''
            zf.writestr(f"OEBPS/{xhtml_name}", xhtml_str)
            manifest_items.append(
                f'<item id="{page_id}" href="{xhtml_name}" media-type="application/xhtml+xml"/>'
            )
            spine_items.append(f'<itemref idref="{page_id}"/>')
            nav_points.append(
                f'<navPoint id="nav_{idx}" playOrder="{idx}"><navLabel><text>第 {idx} 頁</text></navLabel><content src="{xhtml_name}"/></navPoint>'
            )
            _progress(progress_cb, idx, len(files), f.name)

        _write_epub_package(zf, book_title, book_uuid, manifest_items, spine_items, nav_points)

    return added


def discover_files_for_task(task_id: int, input_path: Path) -> list[Path]:
    if task_id == 1:
        return sorted(
            f
            for f in input_path.iterdir()
            if f.is_file() and f.suffix.lower() in IMAGE_EXTENSIONS and f.suffix.lower() != ".jpg"
        )
    if task_id == 2:
        return sorted(
            f
            for f in input_path.iterdir()
            if f.is_file() and f.suffix.lower() in IMAGE_EXTENSIONS and f.suffix.lower() != ".png"
        )
    if task_id in (3, 4, 15):
        return sorted(
            f for f in input_path.iterdir() if f.is_file() and f.suffix.lower() in IMAGE_EXTENSIONS
        )
    if task_id in (5, 6, 7, 8, 9, 11, 13):
        return sorted(f for f in input_path.iterdir() if f.is_file() and f.suffix.lower() == ".pdf")
    if task_id == 10:
        return sorted(
            f for f in input_path.iterdir() if f.is_file() and f.suffix.lower() in OFFICE_EXTENSIONS
        )
    if task_id == 12:
        return sorted(f for f in input_path.iterdir() if f.is_file() and f.suffix.lower() == ".epub")
    if task_id == 14:
        return sorted(f for f in input_path.iterdir() if f.is_file() and f.suffix.lower() == ".txt")
    raise ValueError(f"Unknown task_id: {task_id}")


def run_batch_task(
    task_id: int,
    in_dir: str | Path,
    out_dir: str | Path,
    quality: int = 95,
    use_ocr: bool = True,
    ocr_engine: Optional[OcrEngine] = None,
    log_cb: LogCallback = None,
    progress_cb: ProgressCallback = None,
) -> tuple[int, int]:
    """Execute batch conversion for task_id 1..15. Returns (success_count, total_files)."""
    input_path = Path(in_dir)
    output_path = Path(out_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    files = discover_files_for_task(task_id, input_path)
    if not files:
        return 0, 0

    engine = ocr_engine or OcrEngine()

    if task_id == 4:
        ok, _ = merge_images_to_pdf(files, output_path, log_cb=log_cb, progress_cb=progress_cb)
        return ok, len(files)
    if task_id == 11:
        ok, _ = merge_pdfs(files, output_path, log_cb=log_cb, progress_cb=progress_cb)
        return ok, len(files)
    if task_id == 15:
        out_epub = output_path / f"{input_path.name}_漫畫集.epub"
        ok = conv_images_to_epub(files, out_epub, log_cb=log_cb, progress_cb=progress_cb)
        _emit(log_cb, f"=== 成功打包漫畫書: {out_epub.name} ===")
        return ok, len(files)

    handlers = {
        1: lambda f: conv_img(f, output_path, ".jpg", "JPEG", quality),
        2: lambda f: conv_img(f, output_path, ".png", "PNG", quality),
        3: lambda f: conv_img_to_pdf(f, output_path),
        5: lambda f: conv_pdf_to_img(f, output_path, "jpg", quality),
        6: lambda f: conv_pdf_to_img(f, output_path, "png", quality),
        7: lambda f: conv_pdf_to_docx(f, output_path, use_ocr=use_ocr, ocr_engine=engine, log_cb=log_cb),
        8: lambda f: conv_pdf_to_excel(f, output_path, use_ocr=use_ocr, ocr_engine=engine, log_cb=log_cb),
        9: lambda f: conv_pdf_to_txt(f, output_path, use_ocr=use_ocr, ocr_engine=engine, log_cb=log_cb),
        10: lambda f: conv_office_to_pdf(f, output_path),
        12: lambda f: conv_epub_to_pdf(f, output_path),
        13: lambda f: conv_pdf_to_epub(f, output_path, use_ocr=use_ocr, ocr_engine=engine, log_cb=log_cb),
        14: lambda f: conv_txt_to_epub(f, output_path),
    }
    fn = handlers[task_id]
    ok = 0
    total = len(files)
    if task_id in (1, 2, 3, 5, 6, 12) and total > 1:
        from concurrent.futures import ThreadPoolExecutor, as_completed

        workers = min(4, total, (os.cpu_count() or 2))
        done = 0
        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = {pool.submit(fn, f): f for f in files}
            for fut in as_completed(futures):
                f = futures[fut]
                done += 1
                try:
                    res_name = fut.result()
                    ok += 1
                    _emit(log_cb, f"[成功] {f.name} -> {res_name}")
                except Exception as e:
                    _emit(log_cb, f"[失敗] {f.name}: {e}")
                _progress(progress_cb, done, total, f.name)
        return ok, total

    for idx, f in enumerate(files, 1):
        try:
            res_name = fn(f)
            ok += 1
            _emit(log_cb, f"[成功] {f.name} -> {res_name}")
        except Exception as e:
            _emit(log_cb, f"[失敗] {f.name}: {e}")
        _progress(progress_cb, idx, total, f.name)
    return ok, total
