"""Read a scanned (picture) Luminous tax invoice on the server, with open-source PaddleOCR - no OpenCV.

The invoice table is printed with grid lines, so the page is cut into its cells with plain image maths:
long dark rows and columns are the grid. Each cell's text lines are then read by PaddleOCR's text
recognition model (PP-OCRv3, Apache-2.0, run with onnxruntime). The header row's labels say which column
is Qty, Rate and Taxable value, so the numbers always land in the right field.

  read_scanned_invoice(pdf_bytes) -> same shape as invoice_parser.read_invoice(), via invoice_ocr's checks
"""
import io
import os
import re

import numpy as np
from PIL import Image

MODEL = os.path.join(os.path.dirname(os.path.abspath(__file__)), "models", "ch_PP-OCRv3_rec_infer.onnx")
DPI = 200
_session = _chars = None


def _rec():
    global _session, _chars
    if _session is None:
        import onnxruntime as ort
        opts = ort.SessionOptions()
        opts.intra_op_num_threads = 2
        _session = ort.InferenceSession(MODEL, opts, providers=["CPUExecutionProvider"])
        chars = _session.get_modelmeta().custom_metadata_map["character"].splitlines()
        _chars = ["<blank>"] + chars + [" "]
    return _session, _chars


def recognise(strips):
    """Text and confidence for each image strip (one printed line each), by PaddleOCR text recognition."""
    sess, chars = _rec()
    out = []
    for im in strips:
        h = 48
        w = max(16, min(1600, int(round(im.width * h / max(1, im.height)))))
        a = np.asarray(im.convert("RGB").resize((w, h), Image.BILINEAR), dtype=np.float32) / 255.0
        a = ((a - 0.5) / 0.5).transpose(2, 0, 1)[None]
        prob = sess.run(None, {sess.get_inputs()[0].name: a})[0][0]
        idx, conf = prob.argmax(1), prob.max(1)
        text, cs, prev = [], [], 0
        for i, c in zip(idx, conf):
            if i and i != prev and i < len(chars):
                text.append(chars[i])
                cs.append(float(c))
            prev = i
        out.append(("".join(text).strip(), sum(cs) / len(cs) if cs else 0.0))
    return out


def _runs(mask, min_len):
    """Start/end of consecutive True runs at least min_len long."""
    runs, start = [], None
    for i, v in enumerate(list(mask) + [False]):
        if v and start is None:
            start = i
        elif not v and start is not None:
            if i - start >= min_len:
                runs.append((start, i))
            start = None
    return runs


def _grid(dark):
    """Horizontal and vertical grid lines of the page (centres in px)."""
    H, W = dark.shape
    rows = dark.sum(1)
    rows = np.maximum(rows, np.maximum(np.roll(rows, 1), np.roll(rows, -1)))     # a slightly skewed line spans rows
    hl = [(a + b) // 2 for a, b in _runs(rows > 0.45 * W, 1)]
    return hl


def _vlines(dark, y0, y1):
    """Vertical grid lines between two horizontal lines (the columns of that band)."""
    band = dark[y0:y1]
    cols = band.sum(0)
    cols = np.maximum(cols, np.maximum(np.roll(cols, 1), np.roll(cols, -1)))
    return [(a + b) // 2 for a, b in _runs(cols > 0.85 * (y1 - y0), 1)]


def _text_lines(dark, x0, y0, x1, y1, pad=3):
    """Printed text lines inside a cell (top, bottom), from the dark pixels per row."""
    cell = dark[y0 + pad:y1 - pad, x0 + pad:x1 - pad]
    if cell.size == 0:
        return []
    prof = cell.sum(1) > max(1, 0.004 * cell.shape[1])
    return [(y0 + pad + a, y0 + pad + b) for a, b in _runs(prof, 6)]


def _read_cell(img, dark, x0, y0, x1, y1):
    strips, boxes = [], []
    for a, b in _text_lines(dark, x0, y0, x1, y1):
        cols = dark[a:b, x0 + 3:x1 - 3].sum(0)
        cols = (cols > 0) & (cols < (b - a) * 0.95)   # leave out the cell's own border line
        xs = np.where(cols)[0]
        if not len(xs):
            continue
        l, r = x0 + 3 + xs[0], x0 + 3 + xs[-1] + 1
        strips.append(img.crop((max(0, l - 6), max(0, a - 5), min(img.width, r + 6), min(img.height, b + 5))))
        boxes.append((l, a, r, b))
    return [(t, c, bx) for (t, c), bx in zip(recognise(strips), boxes)] if strips else []


HEAD = {"qty": ("qty",), "rate": ("rate(rs", "rate (rs", "rate(r"), "value": ("taxable",), "code": ("itemcode", "item code", "item"),
        "desc": ("description", "descr"), "hsn": ("hsn",), "uom": ("uom",), "sr": ("sr",)}


COLS = ["sr", "code", "desc", "hsn", "qty", "uom", "rate", "disc", "value", "taxrate", "cgst", "sgst", "igst", "net"]


def _table(dark, prev=None):
    """The table's column edges and vertical range. A last page holding only a line or two and the Total
    has grid lines too short to find on their own: it has the previous page's columns, found again here."""
    found = _table_at(dark, 0.2, 0.15, 9)
    if found[0] or not prev:
        return found
    H, W = dark.shape
    near = lambda x: dark[:, max(0, x - 3):x + 4].any(1)
    rows = np.mean([near(x) for x in prev], axis=0) > 0.7          # rows where the old column lines run
    runs = _runs(rows, int(0.02 * H))
    if not runs:
        return None, None, None
    y0, y1 = max(runs, key=lambda r: r[1] - r[0])
    xs = []
    for x in prev:                                                 # snap each edge to the line on this page
        win = range(max(0, x - 25), min(W, x + 26))
        xs.append(max(win, key=lambda c: dark[y0:y1, c].sum()))
    return xs, int(y0), int(y1)


def _table_at(dark, min_col, min_run, close):
    """Column edges and vertical extent of the invoice table, from its vertical grid lines. The table's
    range is where most long vertical lines run together; every line covering that range is a column edge
    (the page frame on the left and right included)."""
    H, W = dark.shape
    cs = dark.sum(0)
    cs = np.maximum(cs, np.maximum(np.roll(cs, 1), np.roll(cs, -1)))
    cols = []
    for a, b in _runs(cs > min_col * H, 1):
        x = (a + b) // 2
        on = np.convolve(dark[:, max(0, x - 2):x + 3].any(1), np.ones(close), "same") > 0   # close small breaks
        cols.append((x, on))
    spans = []
    for x, on in cols:
        runs = _runs(on, int(min_run * H))
        if runs:
            spans.append(max(runs, key=lambda r: r[1] - r[0]))
    if len(spans) < 9:
        return None, None, None
    spans = [s for s in spans if s[1] - s[0] >= min_run * H]
    # the table range: the (start, end) shared by most lines
    best = max(spans, key=lambda s: sum(abs(o[0] - s[0]) < 0.03 * H and abs(o[1] - s[1]) < 0.03 * H for o in spans))
    y0, y1 = best
    keep = [(x, on) for x, on in cols if on[y0 + 5:y1 - 5].mean() > 0.9]
    xs = [x for i, (x, _) in enumerate(keep) if i == 0 or x - keep[i - 1][0] >= 20]
    # read down to where the table's inner lines really end: the Total row is often below the item rows
    ends = []
    for x, on in keep[1:-1]:
        r = next((r for r in _runs(on, 1) if r[0] <= (y0 + y1) // 2 < r[1]), None)
        if r:
            ends.append(r[1])
    y_end = int(np.percentile(ends, 75)) if ends else int(y1)
    return xs, int(y0), max(int(y1), min(y_end, int(y1 + 0.08 * H)))


READ = ("sr", "code", "desc", "hsn", "qty", "uom", "rate", "value")   # columns the check needs


def read_page(img, prev=None):
    """One page as {"w", "h", "boxes", "bounds", "head"}: the text lines of the table's columns as OCR boxes,
    and the column edges (Sr, Item code, Description, HSN, Qty, UOM, Rate, Discount, Taxable value ...)."""
    g = np.asarray(img.convert("L"))
    dark = g < 165
    xs, ty0, ty1 = _table(dark, prev)
    if not xs or len(xs) != len(COLS) + 1:
        return {"w": img.width, "h": img.height, "boxes": [], "bounds": None, "head": _read_head(img, dark, None)}
    bounds = {k: (float(xs[i]), float(xs[i + 1])) for i, k in enumerate(COLS)}
    clean = dark.copy()
    band = clean[ty0:ty1]
    band[band[:, xs[0]:xs[-1]].mean(1) > 0.5] = False   # horizontal grid lines are not text
    boxes = []
    for k in READ:
        x0, x1 = int(bounds[k][0]), int(bounds[k][1])
        for t, c, (l, a, r, b_) in _read_cell(img, clean, x0, ty0, x1, ty1):
            boxes.append({"x0": float(l), "y0": float(a), "x1": float(r), "y1": float(b_), "text": t, "conf": c})
    return {"w": img.width, "h": img.height, "boxes": boxes, "bounds": bounds, "head": _read_head(img, dark, ty0),
            "edges": [int(x) for x in xs]}


def _read_head(img, dark, table_top):
    """Text lines of the header block (invoice number, issue date) at the top of the page."""
    x0, x1 = int(img.width * 0.33), int(img.width * 0.64)
    y1 = int(img.height * 0.22) if not table_top else min(int(img.height * 0.22), table_top)
    return [t for t, c, _ in _read_cell(img, dark, x0, int(img.height * 0.02), x1, y1)]


def page_images(pdf_bytes, dpi=DPI):
    import pypdfium2 as pdfium
    pdf = pdfium.PdfDocument(pdf_bytes)
    for i in range(len(pdf)):
        yield pdf[i].render(scale=dpi / 72, grayscale=True).to_pil()


def read_scanned_invoice(pdf_bytes, name=""):
    """Scanned invoice PDF -> invoice dict with the line checks of invoice_ocr."""
    from invoice_ocr import parse_ocr_invoice
    pages, prev = [], None
    for im in page_images(pdf_bytes):
        page = read_page(im, prev)
        prev = page.get("edges") or prev
        pages.append(page)
    return parse_ocr_invoice(pages, name)
