"""Turn the cells read from a scanned invoice (scan_reader) into invoice lines, and check every line.

scan_reader reads the table cell by cell, so every text lies in a known column (Item code, Description,
HSN, Qty, UOM, Rate, Taxable value). Each invoice line is found by its HSN / UOM cell, which reads cleanly
even where the item code does not (the last line of a page is printed across the Remarks line). Then every
line is checked: Qty x Rate must equal the Taxable value. A quantity the reader missed or misread is taken
from Taxable value / Rate when that is a whole number (the invoice's own arithmetic); anything that still
does not add up is reported, as is a gap between the lines and the printed Total.

pages: [{"w", "h", "bounds": {column: (x0, x1)}, "head": [header texts], "boxes": [{"x0","y0","x1","y1","text","conf"}]}]
Returns the same shape as invoice_parser.read_invoice(), plus "checks" (what was worked out) and
"problems" (what a person must look at).
"""
import re

from invoice_parser import model_key

CODE = re.compile(r"([SH][FT]\d{4}[A-Z0-9]{4}\d{3})")   # Luminous item codes: SF1113C655150, ST1103CXUA180 ...


def _money_options(text):
    """Every money figure on these invoices has 2 decimals, so the digits / 100 is the amount even when the
    reader drops a comma or point ('5.18918' -> 5189.18, '374774' -> 3747.74). A taxable value is often read
    joined to the tax rate ('22.414.3818.00p.00'): that reading without the trailing 18.00 is offered too."""
    t = (text or "").strip().replace(":", ".")
    t = re.sub(r"[^0-9.,]", "", re.split(r"[A-Za-z]", t, maxsplit=1)[0] if re.match(r"\d", t) else t)
    joined = re.match(r"^(.*?\d[.,]?\d{2})18[.,]?00", t)   # amount followed by the tax rate 18.00 (and 0.00)
    border = re.match(r"^(.*\d[.,]\d{2})\d$", t)   # the cell's border line read as one more digit: '5,009.001'
    opts = []
    for v in ((joined.group(1),) if joined else ()) + ((border.group(1),) if border else ()) + (t,):
        d = re.sub(r"[.,]", "", v)
        if d and len(d) <= 9:
            opts.append(int(d) / 100)
    return list(dict.fromkeys(opts))


def _code(t):
    """Item code at the start of t, with reading slips fixed only where the code must have a digit
    (positions 3-6 and the last 3: SF1103BYR0080, SF1103Q808150). Returns (code, end index) or None."""
    m = CODE.match(t)
    if m:
        return m.group(1), m.end()
    if len(t) >= 13 and t[0] in "SH" and t[1] in "FT":
        dig = str.maketrans({"O": "0", "Q": "0", "D": "0", "B": "8", "I": "1", "L": "1", "S": "5", "Z": "2", "G": "6"})
        c = t[:2] + t[2:6].translate(dig) + t[6:10] + t[10:13].translate(dig)
        if CODE.fullmatch(c):
            return c, 13
    return None


def _int(text):
    s = (text or "").strip().replace("O", "0").replace("o", "0").replace("l", "1").replace("I", "1")
    return int(s) if re.fullmatch(r"\d{1,4}", s) else None


def _cx(b):
    return (b["x0"] + b["x1"]) / 2


def _cy(b):
    return (b["y0"] + b["y1"]) / 2


def _pick(qty, rates, values):
    """(qty, rate, value, note, ok): the reading that agrees with the invoice's own arithmetic."""
    fits = [(r, v, round(v / r)) for r in rates for v in values if r > 0 and v > 0
            and abs(v / r - round(v / r)) < 0.005 and 0 < round(v / r) < 1000]
    if fits:
        r, v, q = next((f for f in fits if f[2] == qty), fits[0])
        note = "" if q == qty else (f"qty read as {qty}, value / rate gives {q}" if qty else "qty worked out as value / rate")
        return q, r, v, note, True
    rate, value = (rates or [None])[0], (values or [None])[0]
    if qty and rate and not values:
        return qty, rate, round(qty * rate, 2), "value worked out as qty x rate", True
    if qty and value and not rates:
        return qty, round(value / qty, 2), value, "rate worked out as value / qty", True
    return qty, rate, value, "", bool(qty and rate and value and abs(qty * rate - value) <= 1)


def _parse_grid(pages):
    """Pages read cell by cell (scan_reader): every box lies in a known column of the invoice table."""
    lines, checks, problems = [], [], []
    printed_qty = printed_value = None
    bounds = None
    for pn, page in enumerate(pages, 1):
        head = "".join(page.get("head", [])).replace(" ", "").replace("：", ":")
        pno = re.search(r"Page\s*No\.?:?(\d+)of", head, re.I)
        if pn > 1 and pno and pno.group(1) == "1":
            break   # page 1 again: the duplicate / triplicate copy starts - read the first copy only
        bounds = page.get("bounds") or bounds
        if not bounds:
            continue
        col = lambda b: next((k for k, (l, r) in bounds.items() if l <= _cx(b) < r), None)
        boxes = [dict(b, col=col(b)) for b in page["boxes"]]
        tol = page["h"] * 0.008
        anchors = []
        for b in boxes:
            t = b["text"].replace(" ", "").upper()
            if (b["col"] == "hsn" and re.fullmatch(r"8\d{7}", t)) or (b["col"] == "uom" and re.fullmatch(r"N[O0]S|S[O0]N|N[O0]5", t)) \
                    or (b["col"] == "desc" and re.search(r"8549\d{4}$", t)):
                if not any(abs(_cy(b) - y) < tol * 1.8 for y in anchors):
                    anchors.append(_cy(b))
        anchors.sort()
        for b in boxes:
            if b["text"].strip().lower().startswith("total") and b["col"] in ("desc", "code", "sr"):
                same = [o for o in boxes if abs(_cy(o) - _cy(b)) <= tol * 1.8]
                q = [_int(o["text"]) for o in same if o["col"] == "qty" and _int(o["text"])]
                v = [o2 for o in same if o["col"] == "value" for o2 in _money_options(o["text"])[:1]]
                printed_qty = q[0] if q else printed_qty
                printed_value = v[0] if v else printed_value
                anchors = [y for y in anchors if y < _cy(b) - tol]
        for i, y in enumerate(anchors):
            y_end = anchors[i + 1] - tol * 1.8 if i + 1 < len(anchors) else y + page["h"] * 0.035
            same = [b for b in boxes if abs(_cy(b) - y) <= tol * 1.8]
            pick = lambda k: [b for b in same if b["col"] == k]
            desc = " ".join(re.sub(r"8549\d{4}$", "", b["text"]) for b in sorted(
                (b for b in boxes if b["col"] == "desc" and y - tol * 2 <= _cy(b) < y_end), key=_cy)
                if not b["text"].upper().startswith(("REMARK", "TOTAL"))).strip()
            code = ""
            for b in sorted(pick("code") + [b for b in boxes if b["col"] == "code" and y - tol * 3 <= _cy(b) < y + tol * 3], key=lambda b: abs(_cy(b) - y)):
                t = b["text"].replace(" ", "").upper()
                k = re.search(r"[SH][FT]\d", t[:6])
                found = _code(t[k.start():]) if k else None
                if found:
                    code = found[0]
                    break
            qs = [_int(b["text"]) for b in pick("qty") if _int(b["text"])]
            rates = [o for b in pick("rate") for o in _money_options(b["text"])]
            values = [o for b in pick("value") for o in _money_options(b["text"])]
            qty, rate, value, note, ok = _pick(qs[0] if qs else None, rates, values)
            n = len(lines) + 1
            where = f"line {n} (page {pn}{', ' + code if code else ''})"
            if note:
                checks.append(f"{where}: {note}")
            if not ok:
                problems.append(f"{where}: Qty / Rate / Value could not be read reliably (read {qty} x {rate} = {value})")
            model = model_key(desc) if desc else ""
            if not model or len(model) > 16:
                problems.append(f"{where}: the battery model could not be read from the description ({desc or 'blank'})")
            lines.append({"sr": n, "code": code, "desc": desc, "qty": qty or 0, "rate": rate, "value": value,
                          "model": model or f"UNREAD-{n}", "ocr_ok": ok, "page": pn})
    return lines, checks, problems, printed_qty, printed_value


def parse_ocr_invoice(pages, name=""):
    head = " ".join(t for p in pages[:1] for t in p.get("head", [])).replace("：", ":")
    no = re.search(r"Inv\.?No\.?:?(\d{8,14})", head.replace(" ", ""), re.I) or re.search(r"(1\d{11})", head.replace(" ", ""))
    dt = re.search(r"(\d{2}[./]\d{2}[./]20\d{2})", head)
    lines, checks, problems, printed_qty, printed_value = _parse_grid(pages)
    return _finish(no.group(1) if no else None, dt.group(1).replace("/", ".") if dt else None,
                   lines, checks, problems, printed_qty, printed_value)


def _finish(invoice_no, date, lines, checks, problems, printed_qty, printed_value):
    # a line whose description could not be read (the last line of a page is printed across the Remarks
    # line): if every other line of the invoice at the same rate is one model, it is that model
    for l in lines:
        if l["model"].startswith("UNREAD-") and l["rate"]:
            same = {o["model"] for o in lines if o is not l and o["rate"] == l["rate"] and not o["model"].startswith("UNREAD-")}
            if len(same) == 1:
                l["model"] = same.pop()
                l["desc"] = l["desc"] or f"(model taken from the other lines at Rs {l['rate']:,.2f})"
                problems[:] = [p for p in problems if not p.startswith(f"line {l['sr']} (") or "model" not in p]
                checks.append(f"line {l['sr']} (page {l['page']}): description unreadable - {l['model']}, the only model "
                              f"billed at Rs {l['rate']:,.2f} on this invoice")
    pcs = sum(l["qty"] for l in lines)
    val = round(sum(l["value"] or 0 for l in lines), 2)
    if printed_qty is not None and printed_qty != pcs:
        problems.append(f"Pieces read add up to {pcs}, the invoice's printed Total is {printed_qty}")
    if printed_qty is None and lines:
        problems.append(f"The invoice's printed Total could not be read, so the {pcs} pieces read could not be "
                        "cross-checked - compare them with the scan")
    if printed_value is not None and abs(printed_value - val) > 1:
        problems.append(f"Taxable values read add up to {val:,.2f}, the printed Total is {printed_value:,.2f}")
    return {"invoice_no": invoice_no, "date": date, "recipient": None, "lines": lines,
            "printed_total_qty": printed_qty if printed_qty is not None else pcs, "printed_total_value": printed_value,
            "source": "scan", "checks": checks, "problems": problems}
