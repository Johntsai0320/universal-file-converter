import os
import tkinter as tk

import pytest

os.environ["UNIVERSAL_CONVERTER_NO_AUTOINSTALL"] = "1"

from universal_converter_gui import UniversalConverterApp  # noqa: E402
from universal_converter_gui_1 import UniversalConverterOfficeApp  # noqa: E402


@pytest.mark.skipif(not os.environ.get("DISPLAY"), reason="Requires Xvfb or display server")
def test_office_gui_smoke():
    root = tk.Tk()
    app = UniversalConverterOfficeApp(root)
    assert len(app.tasks) == 11
    assert "公務商用" in root.title()
    root.update_idletasks()
    root.destroy()


@pytest.mark.skipif(not os.environ.get("DISPLAY"), reason="Requires Xvfb or display server")
def test_home_epub_gui_smoke():
    root = tk.Tk()
    app = UniversalConverterApp(root)
    assert len(app.tasks) == 15
    assert "EPUB" in root.title()
    root.update_idletasks()
    root.destroy()
