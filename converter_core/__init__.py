"""Core conversion engine for the Universal File Converter."""

from .deps import configure_environment, ensure_runtime_packages
from .ocr_engine import OcrEngine, group_ocr_lines
from .table_detector import analyze_page_with_ocr, detect_tables_in_image
from .converters import (
    IMAGE_EXTENSIONS,
    OFFICE_EXTENSIONS,
    conv_epub_to_pdf,
    conv_images_to_epub,
    conv_img,
    conv_img_to_pdf,
    conv_office_to_pdf,
    conv_pdf_to_docx,
    conv_pdf_to_epub,
    conv_pdf_to_excel,
    conv_pdf_to_img,
    conv_pdf_to_txt,
    conv_txt_to_epub,
    merge_images_to_pdf,
    merge_pdfs,
    prepare_img,
    run_batch_task,
)

__all__ = [
    "IMAGE_EXTENSIONS",
    "OFFICE_EXTENSIONS",
    "OcrEngine",
    "analyze_page_with_ocr",
    "configure_environment",
    "conv_epub_to_pdf",
    "conv_images_to_epub",
    "conv_img",
    "conv_img_to_pdf",
    "conv_office_to_pdf",
    "conv_pdf_to_docx",
    "conv_pdf_to_epub",
    "conv_pdf_to_excel",
    "conv_pdf_to_img",
    "conv_pdf_to_txt",
    "conv_txt_to_epub",
    "detect_tables_in_image",
    "ensure_runtime_packages",
    "group_ocr_lines",
    "merge_images_to_pdf",
    "merge_pdfs",
    "prepare_img",
    "run_batch_task",
]
