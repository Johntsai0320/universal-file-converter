"""OpenCV-based table grid and merged-cell detection for scanned documents."""

import numpy as np

from .ocr_engine import LogCallback, OcrEngine

try:
    import cv2
except ImportError:
    cv2 = None


def cluster_positions(indices, min_gap: int = 12):
    if len(indices) == 0:
        return []
    clusters = [[int(indices[0])]]
    for idx in indices[1:]:
        idx = int(idx)
        if idx - clusters[-1][-1] <= min_gap:
            clusters[-1].append(idx)
        else:
            clusters.append([idx])
    return [int(round(sum(c) / len(c))) for c in clusters]


def detect_tables_in_image(pil_img):
    """Detect table bounding boxes, grid line coordinates, and merged cells in a PIL image."""
    if cv2 is None:
        return []

    gray = cv2.cvtColor(np.array(pil_img.convert("RGB")), cv2.COLOR_RGB2GRAY)
    binary = cv2.adaptiveThreshold(
        ~gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY, 15, -5
    )
    img_h, img_w = binary.shape
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(35, img_w // 30), 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(35, img_h // 30)))

    horiz_mask = cv2.dilate(
        cv2.morphologyEx(binary, cv2.MORPH_OPEN, h_kernel),
        cv2.getStructuringElement(cv2.MORPH_RECT, (5, 3)),
    )
    vert_mask = cv2.dilate(
        cv2.morphologyEx(binary, cv2.MORPH_OPEN, v_kernel),
        cv2.getStructuringElement(cv2.MORPH_RECT, (3, 5)),
    )

    table_mask = cv2.bitwise_or(horiz_mask, vert_mask)
    contours, _ = cv2.findContours(table_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    tables = []
    for cnt in contours:
        tx, ty, tw, th = cv2.boundingRect(cnt)
        if tw < img_w * 0.3 or th < img_h * 0.08:
            continue

        h_roi = horiz_mask[ty : ty + th, tx : tx + tw]
        v_roi = vert_mask[ty : ty + th, tx : tx + tw]

        y_lines = cluster_positions(np.where(np.sum(h_roi > 0, axis=1) > max(35, tw * 0.08))[0])
        x_lines = cluster_positions(np.where(np.sum(v_roi > 0, axis=0) > max(35, th * 0.08))[0])

        if y_lines and y_lines[0] > 15:
            y_lines.insert(0, 0)
        if y_lines and (th - 1 - y_lines[-1]) > 15:
            y_lines.append(th - 1)
        if x_lines and x_lines[0] > 15:
            x_lines.insert(0, 0)
        if x_lines and (tw - 1 - x_lines[-1]) > 15:
            x_lines.append(tw - 1)

        def _compute_grid_and_merges(xl, yl):
            nr, nc = len(yl) - 1, len(xl) - 1
            if nr < 1 or nc < 2 or nr > 80 or nc > 25:
                return None

            p = {(r, c): (r, c) for r in range(nr) for c in range(nc)}

            def _find(cell):
                while p[cell] != cell:
                    p[cell] = p[p[cell]]
                    cell = p[cell]
                return cell

            def _union(a, b):
                ra, rb = _find(a), _find(b)
                if ra != rb:
                    p[rb] = ra

            # Horizontal merge detection (missing vertical border between adjacent columns)
            for r in range(nr):
                y1, y2 = yl[r], yl[r + 1]
                margin = max(2, int((y2 - y1) * 0.12))
                if y2 - y1 <= margin * 2 + 2:
                    continue
                for c in range(nc - 1):
                    x = xl[c + 1]
                    strip = v_roi[y1 + margin : y2 - margin, max(0, x - 4) : min(tw, x + 5)]
                    if strip.size > 0 and float(np.mean(np.any(strip > 0, axis=1))) < 0.45:
                        _union((r, c), (r, c + 1))

            # Vertical merge detection (missing horizontal border between adjacent rows)
            for r in range(nr - 1):
                y = yl[r + 1]
                for c in range(nc):
                    x1, x2 = xl[c], xl[c + 1]
                    margin = max(2, int((x2 - x1) * 0.12))
                    if x2 - x1 <= margin * 2 + 2:
                        continue
                    strip = h_roi[max(0, y - 4) : min(th, y + 5), x1 + margin : x2 - margin]
                    if strip.size > 0 and float(np.mean(np.any(strip > 0, axis=0))) < 0.45:
                        _union((r, c), (r + 1, c))

            return nr, nc, p, _find

        grid_res = _compute_grid_and_merges(x_lines, y_lines)
        if grid_res is None:
            continue
        n_rows, n_cols, parent, find = grid_res

        # Prune spurious internal grid lines where every row/col merged across them
        keep_x = [x_lines[0]]
        for c in range(n_cols - 1):
            if any(find((r, c)) != find((r, c + 1)) for r in range(n_rows)):
                keep_x.append(x_lines[c + 1])
        keep_x.append(x_lines[-1])

        keep_y = [y_lines[0]]
        for r in range(n_rows - 1):
            if any(find((r, c)) != find((r + 1, c)) for c in range(n_cols)):
                keep_y.append(y_lines[r + 1])
        keep_y.append(y_lines[-1])

        if len(keep_x) != len(x_lines) or len(keep_y) != len(y_lines):
            x_lines, y_lines = keep_x, keep_y
            grid_res = _compute_grid_and_merges(x_lines, y_lines)
            if grid_res is None:
                continue
            n_rows, n_cols, parent, find = grid_res

        comps = {}
        for cell in parent:
            comps.setdefault(find(cell), []).append(cell)

        cell_to_canon = {}
        merges = []
        for cells in comps.values():
            rs = [rc[0] for rc in cells]
            cs = [rc[1] for rc in cells]
            r_min, r_max, c_min, c_max = min(rs), max(rs), min(cs), max(cs)
            if len(cells) == (r_max - r_min + 1) * (c_max - c_min + 1):
                for cell in cells:
                    cell_to_canon[cell] = (r_min, c_min)
                if r_max > r_min or c_max > c_min:
                    merges.append((r_min, c_min, r_max, c_max))
            else:
                for cell in cells:
                    cell_to_canon[cell] = cell

        tables.append(
            {
                "bbox": (tx, ty, tx + tw, ty + th),
                "abs_x": [tx + x for x in x_lines],
                "abs_y": [ty + y for y in y_lines],
                "n_rows": n_rows,
                "n_cols": n_cols,
                "cell_to_canon": cell_to_canon,
                "merges": sorted(merges),
                "cell_items": {},
            }
        )

    tables.sort(key=lambda t: t["bbox"][1])
    return tables


def analyze_page_with_ocr(page, ocr_engine: OcrEngine, log_cb: LogCallback = None):
    """Combine 4-way orientation correction, OpenCV table detection, and OCR cell mapping."""
    img, boxes, txts = ocr_engine.auto_orient_and_ocr(page, log_cb=log_cb)
    is_landscape = img.width > img.height
    tables = detect_tables_in_image(img)
    outside_items = []

    for b, t in zip(boxes, txts):
        clean_t = t.strip()
        if not clean_t:
            continue
        xs = [p[0] for p in b]
        ys = [p[1] for p in b]
        cx = (min(xs) + max(xs)) / 2.0
        cy = (min(ys) + max(ys)) / 2.0
        x_left = min(xs)

        placed = False
        for tbl in tables:
            tx0, ty0, tx1, ty1 = tbl["bbox"]
            if (tx0 - 4) <= cx <= (tx1 + 4) and (ty0 - 4) <= cy <= (ty1 + 4):
                abs_x, abs_y = tbl["abs_x"], tbl["abs_y"]
                r_idx = tbl["n_rows"] - 1
                for r in range(tbl["n_rows"]):
                    if abs_y[r] <= cy <= abs_y[r + 1]:
                        r_idx = r
                        break
                if cy < abs_y[0]:
                    r_idx = 0

                c_idx = tbl["n_cols"] - 1
                for c in range(tbl["n_cols"]):
                    if abs_x[c] <= cx <= abs_x[c + 1]:
                        c_idx = c
                        break
                if cx < abs_x[0]:
                    c_idx = 0

                canon = tbl["cell_to_canon"].get((r_idx, c_idx), (r_idx, c_idx))
                tbl["cell_items"].setdefault(canon, []).append((cy, x_left, clean_t))
                placed = True
                break

        if not placed:
            outside_items.append((cy, x_left, clean_t))

    return img, is_landscape, tables, outside_items
