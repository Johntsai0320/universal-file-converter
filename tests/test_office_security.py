"""Security regression tests for Office COM / LibreOffice conversion and CI SHA pinning."""

from __future__ import annotations

import importlib
import re
import subprocess
import sys
import types
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))


def _load_converters_module():
    """Import converter_core.converters cleanly (stubbing heavy GUI/OCR deps if absent)."""
    try:
        return importlib.import_module("converter_core.converters")
    except ModuleNotFoundError:
        stub_names = [
            "docx",
            "docx.enum",
            "docx.enum.section",
            "docx.oxml",
            "docx.oxml.ns",
            "docx.shared",
            "pymupdf",
            "PIL",
            "PIL.Image",
            "PIL.ImageOps",
            "pillow_heif",
            "converter_core.ocr_engine",
            "converter_core.table_detector",
        ]
        stubs = {}
        for name in stub_names:
            mod = types.ModuleType(name)
            if name == "docx.enum.section":
                mod.WD_ORIENT = MagicMock()
                mod.WD_SECTION = MagicMock()
            elif name == "docx.oxml":
                mod.OxmlElement = MagicMock()
                mod.parse_xml = MagicMock()
            elif name == "docx.oxml.ns":
                mod.nsdecls = MagicMock()
                mod.qn = MagicMock()
            elif name == "docx.shared":
                mod.Inches = MagicMock()
                mod.Pt = MagicMock()
            elif name == "PIL.Image":
                mod.Image = object
            elif name == "pillow_heif":
                mod.register_heif_opener = lambda: None
            elif name == "converter_core.ocr_engine":
                mod.LogCallback = object
                mod.OcrEngine = object
                mod.group_ocr_lines = MagicMock()
                mod.pil_to_png_bytes = MagicMock()
            elif name == "converter_core.table_detector":
                mod.analyze_page_with_ocr = MagicMock()
                mod.detect_tables_in_image = MagicMock()
            stubs[name] = mod

        with patch.dict(sys.modules, stubs):
            sys.modules.pop("converter_core.converters", None)
            mod = importlib.import_module("converter_core.converters")
            return mod


def _make_fake_com(fail_on_save: bool = False):
    pythoncom = types.ModuleType("pythoncom")
    pythoncom.CoInitialize = MagicMock()
    pythoncom.CoUninitialize = MagicMock()

    word_doc = MagicMock()
    excel_wb = MagicMock()
    ppt_pres = MagicMock()
    if fail_on_save:
        word_doc.SaveAs.side_effect = RuntimeError("save failed")
        excel_wb.ExportAsFixedFormat.side_effect = RuntimeError("export failed")
        ppt_pres.SaveAs.side_effect = RuntimeError("save failed")

    word_app = MagicMock()
    word_app.Documents.Open.return_value = word_doc

    excel_app = MagicMock()
    excel_app.Workbooks.Open.return_value = excel_wb

    ppt_app = MagicMock()
    ppt_app.Presentations.Open.return_value = ppt_pres

    apps = {
        "Word.Application": word_app,
        "Excel.Application": excel_app,
        "PowerPoint.Application": ppt_app,
    }
    win32_client = types.ModuleType("win32com.client")
    win32_client.DispatchEx = MagicMock(side_effect=lambda prog_id: apps[prog_id])

    win32_pkg = types.ModuleType("win32com")
    win32_pkg.client = win32_client

    return pythoncom, win32_pkg, win32_client, apps, word_doc, excel_wb, ppt_pres


def test_word_com_disables_macros_and_cleans_up_on_error(tmp_path: Path):
    converters = _load_converters_module()
    pythoncom, win32_pkg, win32_client, apps, word_doc, _, _ = _make_fake_com(fail_on_save=True)
    src = tmp_path / "sample.docx"
    src.write_bytes(b"fake")

    with (
        patch.object(converters.sys, "platform", "win32"),
        patch.dict(sys.modules, {"pythoncom": pythoncom, "win32com": win32_pkg, "win32com.client": win32_client}),
    ):
        with pytest.raises(RuntimeError, match="save failed"):
            converters.conv_office_to_pdf(src, tmp_path)

    word_app = apps["Word.Application"]
    assert word_app.AutomationSecurity == 3
    assert word_app.Visible is False
    assert word_app.DisplayAlerts == 0
    word_app.Documents.Open.assert_called_once_with(
        str(src.resolve()),
        ConfirmConversions=False,
        ReadOnly=True,
        AddToRecentFiles=False,
    )
    word_doc.Close.assert_called_once_with(SaveChanges=False)
    word_app.Quit.assert_called_once()
    pythoncom.CoUninitialize.assert_called_once()


def test_excel_com_disables_macros_links_and_cleans_up_on_error(tmp_path: Path):
    converters = _load_converters_module()
    pythoncom, win32_pkg, win32_client, apps, _, excel_wb, _ = _make_fake_com(fail_on_save=True)
    src = tmp_path / "sample.xlsx"
    src.write_bytes(b"fake")

    with (
        patch.object(converters.sys, "platform", "win32"),
        patch.dict(sys.modules, {"pythoncom": pythoncom, "win32com": win32_pkg, "win32com.client": win32_client}),
    ):
        with pytest.raises(RuntimeError, match="export failed"):
            converters.conv_office_to_pdf(src, tmp_path)

    excel_app = apps["Excel.Application"]
    assert excel_app.AutomationSecurity == 3
    assert excel_app.Visible is False
    assert excel_app.DisplayAlerts is False
    assert excel_app.AskToUpdateLinks is False
    excel_app.Workbooks.Open.assert_called_once_with(
        str(src.resolve()),
        UpdateLinks=0,
        ReadOnly=True,
    )
    excel_wb.Close.assert_called_once_with(False)
    excel_app.Quit.assert_called_once()
    pythoncom.CoUninitialize.assert_called_once()


def test_powerpoint_com_disables_macros_and_cleans_up_on_error(tmp_path: Path):
    converters = _load_converters_module()
    pythoncom, win32_pkg, win32_client, apps, _, _, ppt_pres = _make_fake_com(fail_on_save=True)
    src = tmp_path / "sample.pptx"
    src.write_bytes(b"fake")

    with (
        patch.object(converters.sys, "platform", "win32"),
        patch.dict(sys.modules, {"pythoncom": pythoncom, "win32com": win32_pkg, "win32com.client": win32_client}),
    ):
        with pytest.raises(RuntimeError, match="save failed"):
            converters.conv_office_to_pdf(src, tmp_path)

    ppt_app = apps["PowerPoint.Application"]
    assert ppt_app.AutomationSecurity == 3
    ppt_app.Presentations.Open.assert_called_once_with(
        str(src.resolve()),
        ReadOnly=True,
        Untitled=False,
        WithWindow=False,
    )
    ppt_pres.Close.assert_called_once()
    ppt_app.Quit.assert_called_once()
    pythoncom.CoUninitialize.assert_called_once()


def test_soffice_uses_safe_flags_and_timeout(tmp_path: Path):
    converters = _load_converters_module()
    src = tmp_path / "doc.docx"
    src.write_bytes(b"fake")
    target = tmp_path / "doc.pdf"

    def fake_run(cmd, **kwargs):
        assert "--headless" in cmd
        assert "--norestore" in cmd
        assert "--nofirststartwizard" in cmd
        assert kwargs["timeout"] == converters.OFFICE_CONVERT_TIMEOUT_SECONDS
        target.write_bytes(b"%PDF-1.4")
        return MagicMock(returncode=0)

    with (
        patch.object(converters.sys, "platform", "linux"),
        patch.object(converters.shutil, "which", return_value="/usr/bin/soffice"),
        patch.object(converters.subprocess, "run", side_effect=fake_run),
    ):
        assert converters.conv_office_to_pdf(src, tmp_path) == "doc.pdf"

    with (
        patch.object(converters.sys, "platform", "linux"),
        patch.object(converters.shutil, "which", return_value="/usr/bin/soffice"),
        patch.object(
            converters.subprocess,
            "run",
            side_effect=subprocess.TimeoutExpired(cmd=["soffice"], timeout=120),
        ),
    ):
        with pytest.raises(RuntimeError, match="逾時"):
            converters.conv_office_to_pdf(src, tmp_path)


def test_build_exe_workflow_actions_pinned_to_sha():
    wf = (REPO_ROOT / ".github" / "workflows" / "build-exe.yml").read_text(encoding="utf-8")
    uses_entries = re.findall(r"uses:\s*(\S+)", wf)
    assert len(uses_entries) > 0
    for entry in uses_entries:
        assert re.match(r"^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+@[0-9a-f]{40}$", entry), entry
