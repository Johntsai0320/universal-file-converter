"""Environment configuration and optional auto-install guard."""

import importlib.util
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

    required_modules = (
        "PIL",
        "pillow_heif",
        "pymupdf",
        "docx",
        "openpyxl",
        "cv2",
        "numpy",
        "opencc",
    )
    if all(importlib.util.find_spec(mod) is not None for mod in required_modules):
        return

    required_packages = [
        "Pillow",
        "pillow-heif",
        "pymupdf",
        "pdf2docx",
        "openpyxl",
        "python-docx",
        "rapidocr",
        "onnxruntime",
        "opencc-python-reimplemented",
        "opencv-python-headless",
        "numpy",
    ]
    if sys.platform == "win32":
        required_packages.append("pywin32")

    subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade"] + required_packages)
