"""
Parsers for the two source spreadsheets the customer maintains:

  * Order Recap ("PI-VNVN" sheet) -- one row per SKU (style + color + size),
    one column per PO / invoice, quantity ordered in each cell.
  * Shipping Info ("shipping info" sheet) -- one column per PO / invoice,
    one row per field (company name, address, courier, etc).

Both files use the SAME "transposed" layout: a block of columns (or rows,
for the item side) describes each PO, and the PO code in the header lets
us join the two files together.
"""
from dataclasses import dataclass, field
import re

import openpyxl


def _norm_po(value) -> str:
    """'HLF27U001246-PI-VNVN' -> 'HLF27U001246' (also tolerates plain codes)."""
    if value is None:
        return ""
    s = str(value).strip()
    return s.split("-PI-")[0].split("-VNVN")[0].strip()


@dataclass
class OrderItem:
    style_no: str
    color: str
    style_color: str
    style_name: str
    colorway: str
    gender: str
    project_type: str
    size: str
    sku: str
    fob: float
    multiplier: float
    sample_price: float
    hts: dict  # region -> hts code, e.g. {"US": "...", "CA": "...", ...}
    notes: str
    qty: int


@dataclass
class OrderRecap:
    po_meta: dict  # po_code -> {"region":..., "account":..., "raw": original header string}
    items_by_po: dict  # po_code -> list[OrderItem]


ORDER_RECAP_FIELD_ROW = 5
ORDER_RECAP_DATA_START_ROW = 6
ORDER_RECAP_PO_ROW = 2
ORDER_RECAP_REGION_ROW = 3
ORDER_RECAP_ACCOUNT_ROW = 4
ORDER_RECAP_PO_COL_START = 23  # column W

REGION_HTS_COLS = {"US": 17, "CA": 18, "CN": 19, "JP": 20, "EU": 21, "UK": 22}  # Q..V


def load_order_recap(path: str) -> OrderRecap:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["PI-VNVN"] if "PI-VNVN" in wb.sheetnames else wb[wb.sheetnames[0]]

    # find the last data row (before the grand-total row, which repeats "TOTAL"/blank in col A)
    last_row = ws.max_row
    for r in range(ORDER_RECAP_DATA_START_ROW, ws.max_row + 1):
        if ws.cell(row=r, column=1).value in (None, "", "TOTAL"):
            last_row = r - 1
            break

    po_meta = {}
    po_cols = {}
    for c in range(ORDER_RECAP_PO_COL_START, ws.max_column + 1):
        raw = ws.cell(row=ORDER_RECAP_PO_ROW, column=c).value
        po = _norm_po(raw)
        if not po or po.upper() == "PO #".upper():
            continue
        po_meta[po] = {
            "raw": raw,
            "region": ws.cell(row=ORDER_RECAP_REGION_ROW, column=c).value,
            "account": ws.cell(row=ORDER_RECAP_ACCOUNT_ROW, column=c).value,
        }
        po_cols[po] = c

    items_by_po = {po: [] for po in po_meta}

    for r in range(ORDER_RECAP_DATA_START_ROW, last_row + 1):
        style_no = ws.cell(row=r, column=5).value  # E
        if style_no in (None, ""):
            continue
        hts = {region: ws.cell(row=r, column=col).value for region, col in REGION_HTS_COLS.items()}
        base = dict(
            style_no=str(style_no).strip(),
            color=ws.cell(row=r, column=6).value,  # F Color Code
            style_color=ws.cell(row=r, column=7).value,  # G
            style_name=ws.cell(row=r, column=8).value,  # H
            colorway=ws.cell(row=r, column=9).value,  # I
            gender=ws.cell(row=r, column=10).value,  # J Division (Men's/Women's)
            project_type=ws.cell(row=r, column=11).value,  # K
            size=ws.cell(row=r, column=12).value,  # L
            sku=ws.cell(row=r, column=13).value,  # M
            fob=ws.cell(row=r, column=14).value or 0,  # N
            multiplier=ws.cell(row=r, column=15).value or 0,  # O
            sample_price=ws.cell(row=r, column=16).value or 0,  # P
            hts=hts,
            notes=ws.cell(row=r, column=23).value,  # W
        )
        for po, col in po_cols.items():
            qty = ws.cell(row=r, column=col).value
            if isinstance(qty, (int, float)) and qty and qty > 0:
                items_by_po[po].append(OrderItem(qty=int(qty), **base))

    return OrderRecap(po_meta=po_meta, items_by_po=items_by_po)


SHIP_FIELD_ALIASES = {
    "cutoff_date": "XF / Cutoff Date",
    "order_reference": "Order Reference #",
    "region": "Region",
    "account": "Order",
    "company_name": "Company Name",
    "attn": "Attn",
    "address1": "Address Line 1",
    "address2": "Address Line 2",
    "address3": "Address Line 3",
    "city_state": "City & State",
    "zip": "Zip/Postal Code",
    "country": "Country",
    "residential": "Is this a Residential address?(AWB ONLY)",
    "phone": "Phone Number",
    "email": "Email Address",
    "ff_vendor": "FF SHIPPING VENDOR",
    "ff_method": "FF SHIPPING METHOD",
    "courier_vendor": "COURIER SHIPPING VENDOR",
    "courier_account": "COURIER SHIPPING ACCOUNT",
    "courier_method": "COURIER SHIPPING METHOD",
    "account_zip": "Zip/Postal Code Associated with Account",
    "description_of_goods": "Description of Goods",
    "invoice_ref": "Reference 1/Invoice No.",
    "po_ref": "Reference 2/Purchase No.",
    "tax_id": "Receiver's Tax ID for Customers (Courier ONLY)",
    "entity_type": "Entity Type",
    "ci_costing": "Commercial Invoice Costing",
    "notes": "Notes",
    "submitted_by": "Order Submitted By",
}


def load_shipping_info(path: str) -> dict:
    """Returns po_code -> dict(field_key -> value) using SHIP_FIELD_ALIASES keys."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["shipping info"] if "shipping info" in wb.sheetnames else wb[wb.sheetnames[0]]

    label_to_row = {}
    for r in range(1, ws.max_row + 1):
        label = ws.cell(row=r, column=1).value
        if label:
            label_to_row[str(label).strip()] = r

    result = {}
    for c in range(2, ws.max_column + 1):
        ref_row = label_to_row.get(SHIP_FIELD_ALIASES["order_reference"])
        if not ref_row:
            break
        po_raw = ws.cell(row=ref_row, column=c).value
        po = _norm_po(po_raw)
        if not po:
            continue
        rec = {}
        for key, label in SHIP_FIELD_ALIASES.items():
            r = label_to_row.get(label)
            rec[key] = ws.cell(row=r, column=c).value if r else None
        result[po] = rec
    return result


def derive_invoice_title(shipping_rec: dict) -> str:
    """'HOKA F27 SMS-US' style label, e.g. 'HOKA F27 SMS-' + region."""
    region = (shipping_rec.get("region") or "").strip()
    return f"HOKA F27 SMS-{region}" if region else "HOKA F27 SMS"


def derive_po_name(shipping_rec: dict) -> str:
    """'HOKA F27 A&A Inline PO-US Key Rep - Kevin Lunt' -> 'HOKA F27 A&A INLINE'"""
    ref = shipping_rec.get("invoice_ref") or ""
    m = re.match(r"(.*?)\s+PO-", ref)
    name = m.group(1) if m else ref
    return name.upper().strip()
