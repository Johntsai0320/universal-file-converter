"""Environment configuration and optional auto-install guard."""

import os
import subprocess
import sys
import warnings


def configure_environment() -> None:
    """Suppress noisy fitz FutureWarnings and disable unused PyMuPDF layout model."""
    warnings.filterwarnings("ignore", category=FutureWarning)
    os.environ.setdefault("PYMUPDF_LAYOUT", "0")


def ensure_runtime_packages() -> None:
    """Install missing runtime dependencies when running unfrozen as a desktop script."""
    configure_environment()
    if getattr(sys, "frozen", False):
        return
    if os.environ.get("UNIVERSAL_CONVERTER_NO_AUTOINSTALL") == "1":
        return

    required_packages = [
        "Pillow",
        "pillow-heif",
        "pymupdf",
        "pdf2docx",
        "pandas",
        "openpyxl",
        "python-docx",
        "rapidocr",
        "onnxruntime",
        "opencc-python-reimplemented",
        "numpy",
    ]
    if sys.platform == "win32":
        required_packages.extend(["pywin32", "opencv-python"])
    else:
        required_packages.append("opencv-python-headless")

    try:
        from PIL import Image, ImageOps  # noqa: F401
        from pillow_heif import register_heif_opener  # noqa: F401
        import pymupdf  # noqa: F401
        import docx  # noqa: F401
        import cv2  # noqa: F401
        import numpy  # noqa: F401
        from opencc import OpenCC  # noqa: F401
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade"] + required_packages)
