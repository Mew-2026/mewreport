"""Read a tax invoice typed into Excel / CSV - for invoices that arrive only as a scanned copy.

Format (public/invoice_template.xlsx):
  Invoice No | <number>          (optional rows above the table, any order)
  Date       | <dd.mm.yyyy>
  Sr | Item code | Description | Qty | Rate (Rs) | Taxable value (Rs)
  ... one row per invoice line ...
  TOTAL | | | <total pcs printed on the invoice>      (optional)

Every line is checked before it is used: Qty x Rate must equal the Taxable value typed from the invoice
(when given), and the pieces must add up to the TOTAL row (when given). Mistakes come back as plain
messages naming the line, so a typing slip never reaches the report. Returns the same shape as
invoice_parser.read_invoice(), so the rest of the check is unchanged.

  python invoice_excel.py --template public/invoice_template.xlsx   # write the format file
"""
import csv
import io
import os
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from invoice_parser import model_key

COLS = {"sr": ("sr", "s.no", "sl"), "code": ("item code", "code"), "desc": ("desc", "material", "battery", "model"),
        "qty": ("qty", "quantity", "pcs", "nos"), "rate": ("rate",), "value": ("taxable", "value", "amount")}


def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").replace("₹", "").strip())
    except (TypeError, ValueError):
        return None


def _header(row):
    cols = {}
    for i, v in enumerate(row):
        t = str(v or "").strip().lower()
        if not t:
            continue
        for key, words in COLS.items():
            if key not in cols and any(t.startswith(w) or w in t for w in words):
                if key == "desc" and "code" in t:
                    continue
                cols[key] = i
                break
    return cols if {"desc", "qty", "rate"} <= cols.keys() else None


def _rows(src, name):
    if isinstance(src, (bytes, bytearray)):
        src = io.BytesIO(src)
    if os.path.splitext(name or "")[1].lower() == ".csv":
        data = src.read() if hasattr(src, "read") else open(src, "rb").read()
        return list(csv.reader(io.StringIO(data.decode("utf-8-sig", errors="replace"))))
    try:
        wb = load_workbook(src, read_only=True, data_only=True)
    except Exception:
        raise ValueError("Invoice: not an Excel file (.xlsx) or CSV")
    return [tuple(r) for r in wb.worksheets[0].iter_rows(values_only=True)]


def read_invoice_excel(src, name=None):
    name = name or (src if isinstance(src, str) else "")
    table = _rows(src, name)
    info, h, cols = {}, None, None
    for n, row in enumerate(table[:40]):
        cols = _header(row)
        if cols:
            h = n
            break
        label = str(row[0] or "").strip().lower() if row else ""
        value = next((v for v in row[1:] if v not in (None, "")), None) if row else None
        if value is not None and ("inv" in label and "no" in label or label in ("invoice", "invoice no", "invoice number")):
            info["invoice_no"] = re.sub(r"\.0$", "", str(value).strip())
        elif value is not None and "date" in label:
            info["date"] = value.strftime("%d.%m.%Y") if hasattr(value, "strftime") else str(value).strip()
    if h is None:
        raise ValueError("Invoice Excel: header row not found - it needs the columns Description, Qty and Rate "
                         "(download the Invoice Excel format)")

    get = lambda row, k: row[cols[k]] if k in cols and cols[k] < len(row) else None
    lines, problems, total = [], [], None
    for n, row in enumerate(table[h + 1:], start=h + 2):
        first = " ".join(str(v or "") for v in row[:3]).strip().lower()
        if first.startswith("total"):
            total = _num(get(row, "qty"))
            break
        desc = " ".join(str(get(row, "desc") or "").split())
        qty, rate, value = _num(get(row, "qty")), _num(get(row, "rate")), _num(get(row, "value"))
        if not desc and qty is None and rate is None:
            continue   # blank row
        where = f"Row {n}" + (f" ({desc})" if desc else "")
        if not desc:
            problems.append(f"{where}: description is empty")
            continue
        if qty is None or qty <= 0 or qty != int(qty):
            problems.append(f"{where}: Qty must be a whole number above 0 (found {get(row, 'qty')!r})")
            continue
        if rate is None or rate <= 0:
            problems.append(f"{where}: Rate is missing")
            continue
        if value is not None and abs(qty * rate - value) > 1:
            problems.append(f"{where}: {int(qty)} x {rate:,.2f} = {qty * rate:,.2f}, but Taxable value says {value:,.2f} "
                            "- check the Qty or the Rate")
        sr = _num(get(row, "sr"))
        lines.append({"sr": int(sr) if sr else len(lines) + 1, "code": str(get(row, "code") or "").strip(),
                      "desc": desc, "qty": int(qty), "rate": rate, "value": value if value is not None else round(qty * rate, 2),
                      "model": model_key(desc)})
    pcs = sum(l["qty"] for l in lines)
    if total is not None and int(total) != pcs:
        problems.append(f"TOTAL row says {int(total)} pcs but the lines add up to {pcs} - a line is missing or a Qty is wrong")
    if problems:
        raise ValueError("Invoice Excel " + os.path.basename(name or "") + ": please correct -\n" + "\n".join(problems[:12])
                         + (f"\n...and {len(problems) - 12} more" if len(problems) > 12 else ""))
    if not lines:
        raise ValueError("Invoice Excel: no invoice lines found under the header row")
    return {"invoice_no": info.get("invoice_no"), "date": info.get("date"), "recipient": None, "lines": lines,
            "printed_total_qty": int(total) if total is not None else pcs, "source": "excel"}


EXAMPLE = [  # first lines of scanned invoice 102620008680 (01.12.2026), as an example
    (1, "SF1103BYR0080", "SCR-LUM 12V80AH ILST10036 TUB BTY V16", 3, 1979.40, 5938.20),
    (2, "SF1113C484150", "S-LUM12V150AHLPTT12150H V20 FNSD BTY SLR", 2, 4564.56, 9129.12),
    (3, "SF1147C575220", "S-AMAZE 12V220AH 5260TT FNSD BTY", 1, 5477.47, 5477.47),
    (4, "SF1113C655150", "S-LUM 12V150AH LPTT12150H FNSD V21 R2 SL", 28, 4564.56, 127807.68),
]


def write_template(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Invoice"
    thin = Side(style="thin", color="B7C4D1")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    head = PatternFill("solid", fgColor="0F3D63")
    ws.append(["Invoice No", "102620008680"])
    ws.append(["Date", "01.12.2026"])
    ws.append([])
    ws.append(["Sr", "Item code", "Description", "Qty", "Rate (Rs)", "Taxable value (Rs)"])
    for c in ws[4]:
        c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), head, box
        c.alignment = Alignment(horizontal="center")
    for r in EXAMPLE:
        ws.append(list(r))
        for c in ws[ws.max_row]:
            c.border = box
        ws.cell(ws.max_row, 5).number_format = ws.cell(ws.max_row, 6).number_format = "#,##0.00"
    ws.append(["TOTAL", None, None, sum(r[3] for r in EXAMPLE)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    for cell in ("A1", "A2"):
        ws[cell].font = Font(bold=True)
    for col, wd in zip("ABCDEF", [12, 18, 46, 8, 12, 18]):
        ws.column_dimensions[col].width = wd
    info = wb.create_sheet("How to fill")
    for t in ["Invoice - Excel format (for invoices received only as a scanned copy)", "",
              "1. Fill Invoice No and Date at the top.",
              "2. One row per invoice line: Sr, Item code, Description, Qty, Rate (Rs), Taxable value (Rs) - copied from the invoice.",
              "   Description must contain the model as printed (e.g. LPTT12150H, 5260TT, ILST10036).",
              "3. Put the invoice's total pieces in the TOTAL row (Qty column).",
              "4. The app checks every line: Qty x Rate must equal the Taxable value, and the lines must add up to TOTAL.",
              "5. Copy only the FIRST copy of the invoice (a scan often has the original, duplicate and triplicate).",
              "6. Save as .xlsx and choose it under Invoices, together with any PDF invoices of the same load.",
              "The rows on the 'Invoice' tab are an example - replace them with your invoice."]:
        info.append([t])
    info["A1"].font = Font(bold=True, size=13)
    info.column_dimensions["A"].width = 110
    wb.save(path)


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--template":
        write_template(sys.argv[2])
        print("wrote", sys.argv[2])
    elif len(sys.argv) == 2:
        inv = read_invoice_excel(sys.argv[1])
        for l in inv["lines"]:
            print(l["sr"], l["code"], l["model"], l["qty"], l["rate"], sep="\t")
        print(inv["invoice_no"], inv["date"], sum(l["qty"] for l in inv["lines"]), "pcs")
    else:
        sys.exit(__doc__)
