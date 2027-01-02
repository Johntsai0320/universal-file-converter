"""OCR engine wrapper with 4-way orientation detection and Simplified-to-Traditional Chinese conversion."""

import io
from typing import Callable, Optional

import pymupdf
from PIL import Image

_UNSET = object()
_DEFAULT_CC = _UNSET


def _get_default_cc():
    global _DEFAULT_CC
    if _DEFAULT_CC is _UNSET:
        try:
            from opencc import OpenCC

            _DEFAULT_CC = OpenCC("s2tw")
        except ImportError:
            _DEFAULT_CC = None
    return _DEFAULT_CC


LogCallback = Optional[Callable[[str], None]]


def _emit(log_cb: LogCallback, message: str) -> None:
    if log_cb is not None:
        log_cb(message)


def pil_to_png_bytes(pil_img: Image.Image) -> bytes:
    buf = io.BytesIO()
    pil_img.save(buf, format="PNG")
    return buf.getvalue()


def extract_ocr_items(result):
    """Unify RapidOCR output formats (v3.x object, tuple, or list) into (boxes, txts, scores)."""
    boxes, txts, scores = [], [], []
    if hasattr(result, "boxes") and hasattr(result, "txts"):
        if result.boxes is not None and result.txts is not None:
            boxes = list(result.boxes)
            txts = list(result.txts)
            raw_scores = getattr(result, "scores", None)
            scores = list(raw_scores) if raw_scores is not None else [1.0] * len(txts)
    elif isinstance(result, tuple) and result[0]:
        for item in result[0]:
            if len(item) >= 2:
                boxes.append(item[0])
                txts.append(item[1])
                scores.append(float(item[2]) if len(item) >= 3 else 1.0)
    elif isinstance(result, list):
        for item in result:
            if len(item) >= 2:
                boxes.append(item[0])
                txts.append(item[1])
                scores.append(float(item[2]) if len(item) >= 3 else 1.0)
    return boxes, txts, [float(s) for s in scores]


def calc_orientation_score(txts, scores) -> float:
    return sum(s * len(t.strip()) for t, s in zip(txts, scores) if s >= 0.5)


def group_ocr_lines(items, y_tol: float = 14):
    """Merge OCR items lying on the same horizontal visual line, ordered left-to-right."""
    if not items:
        return []
    items_sorted = sorted(items, key=lambda x: (x[0], x[1]))
    lines = []
    current = []
    last_y = None
    for yc, xl, txt in items_sorted:
        if last_y is None or abs(yc - last_y) <= y_tol:
            current.append((xl, txt))
            if last_y is None:
                last_y = yc
        else:
            current.sort(key=lambda x: x[0])
            lines.append("  ".join(x[1] for x in current))
            current = [(xl, txt)]
            last_y = yc
    if current:
        current.sort(key=lambda x: x[0])
        lines.append("  ".join(x[1] for x in current))
    return lines


class OcrEngine:
    """Lazy-loading RapidOCR engine with automatic 0/90/180/270 orientation correction."""

    def __init__(self, cc_converter=_UNSET):
        self._ocr_instance = None
        self._cc_converter = cc_converter

    @property
    def cc(self):
        if self._cc_converter is _UNSET:
            self._cc_converter = _get_default_cc()
        return self._cc_converter

    @cc.setter
    def cc(self, value):
        self._cc_converter = value

    def init_engine(self, log_cb: LogCallback = None):
        if self._ocr_instance is not None:
            return self._ocr_instance

        _emit(log_cb, "[系統] 正在載入 OCR 辨識引擎...")
        try:
            from rapidocr import RapidOCR

            self._ocr_instance = RapidOCR()
            _emit(log_cb, "[系統] RapidOCR 引擎載入成功！")
            return self._ocr_instance
        except ImportError:
            try:
                from rapidocr_onnxruntime import RapidOCR

                self._ocr_instance = RapidOCR()
                _emit(log_cb, "[系統] RapidOCR (ONNX) 引擎載入成功！")
                return self._ocr_instance
            except Exception as ex:
                _emit(log_cb, f"[OCR 警告] 無法啟動 OCR 引擎: {ex}")
                self._ocr_instance = False
                return False
        except Exception as ex:
            _emit(log_cb, f"[OCR 警告] 無法啟動 OCR 引擎: {ex}")
            self._ocr_instance = False
            return False

    @staticmethod
    def _call_ocr(ocr, img_input, use_cls: bool = False):
        try:
            return ocr(img_input, use_cls=use_cls)
        except TypeError:
            return ocr(img_input)

    def auto_orient_and_ocr(self, page, log_cb: LogCallback = None):
        """Render a PyMuPDF page, detect 0/90/180/270 orientation, and return (pil_img, boxes, txts)."""
        import numpy as np

        ocr = self.init_engine(log_cb=log_cb)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(2.0, 2.0), alpha=False)
        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        if pix.n == 1:
            arr = np.repeat(arr, 3, axis=2)
        elif pix.n > 3:
            arr = arr[:, :, :3]
        img = Image.fromarray(arr)

        if not ocr:
            return img, [], []

        res0 = self._call_ocr(ocr, arr, use_cls=False)
        boxes0, txts0, scores0 = extract_ocr_items(res0)

        vert_cnt, horiz_cnt = 0, 0
        for b in boxes0:
            xs = [p[0] for p in b]
            ys = [p[1] for p in b]
            w, h = max(xs) - min(xs), max(ys) - min(ys)
            if h > w * 1.2:
                vert_cnt += 1
            elif w > h * 1.2:
                horiz_cnt += 1

        avg_s0 = (sum(scores0) / len(scores0)) if scores0 else 0.0
        if horiz_cnt >= vert_cnt and avg_s0 >= 0.88:
            best_img, best_boxes, best_txts = img, boxes0, txts0
        elif vert_cnt > horiz_cnt:
            arr_ccw = np.ascontiguousarray(np.rot90(arr, 1))
            res_ccw = self._call_ocr(ocr, arr_ccw, use_cls=False)
            b_ccw, t_ccw, s_ccw = extract_ocr_items(res_ccw)
            q_ccw = calc_orientation_score(t_ccw, s_ccw)

            arr_cw = np.ascontiguousarray(np.rot90(arr, 3))
            res_cw = self._call_ocr(ocr, arr_cw, use_cls=False)
            b_cw, t_cw, s_cw = extract_ocr_items(res_cw)
            q_cw = calc_orientation_score(t_cw, s_cw)

            if q_ccw >= q_cw:
                _emit(log_cb, "  -> 偵測到橫印側躺，已自動逆時針旋轉 90° 校正正立")
                best_img, best_boxes, best_txts = Image.fromarray(arr_ccw), b_ccw, t_ccw
            else:
                _emit(log_cb, "  -> 偵測到橫印側躺，已自動順時針旋轉 90° 校正正立")
                best_img, best_boxes, best_txts = Image.fromarray(arr_cw), b_cw, t_cw
        else:
            best_img, best_boxes, best_txts = img, boxes0, txts0
            if avg_s0 < 0.80:
                arr_180 = np.ascontiguousarray(np.rot90(arr, 2))
                res_180 = self._call_ocr(ocr, arr_180, use_cls=False)
                b_180, t_180, s_180 = extract_ocr_items(res_180)
                if calc_orientation_score(t_180, s_180) > calc_orientation_score(txts0, scores0) * 1.15:
                    _emit(log_cb, "  -> 偵測到頁面上下顛倒，已自動旋轉 180° 校正")
                    best_img, best_boxes, best_txts = Image.fromarray(arr_180), b_180, t_180

        if self.cc and best_txts:
            best_txts = [self.cc.convert(t) for t in best_txts]

        return best_img, best_boxes, best_txts
