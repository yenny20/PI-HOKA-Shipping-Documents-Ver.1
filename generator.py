"""
Core document generator.

Builds ONE combined workbook (CI, PL, INVOICE, INVOICE CMP, PACKING LIST)
for a single PO / invoice number, starting from the two customer-provided
templates and never touching any cell we don't have to. See README.md for
the full explanation of what is automatic vs. what the user must confirm
by hand (unit price, ship date, carton dimensions, per-line net weight).
"""
from dataclasses import dataclass, field
from datetime import date, datetime

import openpyxl

from xlsx_utils import (
    copy_sheet_into,
    clean_external_refs,
    clone_row_style,
    insert_rows_with_style,
    delete_rows,
    snapshot_row_style,
    paint_row_style,
    clear_row_values,
)
from numwords import say_total_usd

CI_PL_TEMPLATE = "CI_PL_template.xlsx"
INVOICE_TEMPLATE = "INVOICE_template.xlsx"


# ---------------------------------------------------------------------------
# Row-layout constants captured from the customer's example files.
# These describe WHERE the item table and the footer blocks sit relative to
# each other in the untouched template -- not anything we are changing.
# ---------------------------------------------------------------------------

CI_ITEM_START = 14
CI_ORIG_N = 52  # rows 14..65 in the example
CI_OFFSETS = dict(TOTAL=3, SAY_TOTAL=5, DESC=7, MARKS=9, PRODUCT_TYPE=11, WOOD=12, COUNTRY=14, SHIPPED_BY=16, AWB=18)

PL_ITEM_START = 12
PL_ORIG_N = 52  # rows 12..63 in the example
# (PL's own footer block in the example has an inconsistent SUM range --
#  see README "Known simplifications" -- so we rebuild a clean, single
#  carton footer instead of shifting the original one.)
PL_TOTAL_OFFSET = 2
PL_NOTE_OFFSET = 4

INV_ITEM_START = 27
INV_ORIG_N = 33  # rows 27..59 in the example
INV_OFFSETS = dict(TOTAL=2, SIGN1=6, SIGN2=7, SIGN3=14)

CMP_ITEM_START = 27
CMP_ORIG_N = 33
CMP_OFFSETS = dict(TOTAL=2, SIGN1=4, SIGN2=11)

PACK_ITEM_START = 26
PACK_ORIG_N = 52  # rows 26..77 in the example
PACK_OFFSETS = dict(TOTAL=1, SIGN1=6, SIGN2=7, SIGN3=14)


@dataclass
class Carton:
    """One physical carton: its number (as it will appear on the outer
    box / on the C/NO. column) and its outer dimensions."""
    carton_no: int
    l_cm: float
    w_cm: float
    h_cm: float


@dataclass
class DetailLine:
    """One row of the CI / PL / PACKING LIST tables -- one SKU (style + color + size)."""
    style_no: str
    style_name: str
    hts_code: str
    content_en: str
    color: str
    size: str
    gender: str
    qty: int
    unit_price: float
    vn_name: str
    vn_brand: str
    vn_purpose: str
    net_weight_kg: float = 0.2
    carton_no: int = 1


@dataclass
class StyleLine:
    """One row of the INVOICE / INVOICE CMP tables -- quantities summed across colors/sizes of a style."""
    style_no: str
    style_name: str
    hts_code: str
    qty: int
    unit_price: float


@dataclass
class DocContext:
    po_number: str
    invoice_title: str          # e.g. "HOKA F27 SMS-US"
    po_name: str                # e.g. "HOKA F27 A&A INLINE"
    po_header: str              # buyer company name, e.g. "Deckers Brands"
    currency: str
    actual_ship_date: date
    sailing_date: date
    invoice_date: date
    carrier: str
    port_of_loading: str
    final_destination_country: str
    ship_country_label: str      # e.g. "US" for PL "SHIP TO COUNTRY"
    buyer_company: str
    buyer_attn: str
    buyer_address1: str
    buyer_city_state: str
    buyer_country: str
    buyer_zip: str
    buyer_phone: str
    buyer_email: str
    description_of_goods: str
    product_type_note: str
    country_of_origin: str
    detail_lines: list          # list[DetailLine]
    style_lines: list           # list[StyleLine]
    cartons: list = field(default_factory=lambda: [Carton(1, 60, 39, 30)])  # list[Carton]
    awb_no: str = ""


def build_style_lines(detail_lines):
    by_style = {}
    order = []
    for d in detail_lines:
        if d.style_no not in by_style:
            by_style[d.style_no] = StyleLine(d.style_no, d.style_name, d.hts_code, 0, d.unit_price)
            order.append(d.style_no)
        by_style[d.style_no].qty += d.qty
    return [by_style[s] for s in order]


def _carton_lookup(cartons):
    by_no = {c.carton_no: c for c in cartons}
    default = cartons[0] if cartons else Carton(1, 60, 39, 30)
    return by_no, default


def _carton_ordered(detail_lines):
    """Stable-sort detail lines by carton_no, keeping each carton's items
    contiguous (needed so we can represent one carton as one merged
    block of rows) while preserving relative order within a carton.
    Returns a list of (original_index, item) -- original_index is the
    item's position in the UN-sorted list, i.e. its row offset in CI,
    which PL's cross-sheet formulas need to point at the right CI row.
    """
    indexed = list(enumerate(detail_lines))
    indexed.sort(key=lambda t: t[1].carton_no)
    return indexed


def _carton_blocks(carton_ordered_items, row_start):
    """Given the carton-ordered (original_index, item) list and the sheet
    row the first of them lands on, yield (carton_no, block_start_row,
    block_end_row, [(row, original_index, item), ...]) per contiguous
    carton block."""
    blocks = []
    current_no = None
    current = []
    row = row_start
    block_start = row_start
    for orig_idx, item in carton_ordered_items:
        if current_no is not None and item.carton_no != current_no:
            blocks.append((current_no, block_start, row - 1, current))
            current = []
            block_start = row
        current_no = item.carton_no
        current.append((row, orig_idx, item))
        row += 1
    if current:
        blocks.append((current_no, block_start, row - 1, current))
    return blocks


def _set_row_count(ws, item_start, orig_n, target_n, style_source_offset=-1):
    """Grow/shrink the item block from orig_n rows to target_n rows,
    keeping every row below it (footer/signature blocks) intact and in
    the right place. style_source_offset=-1 means 'clone the style of the
    last original item row' (the usual case)."""
    delta = target_n - orig_n
    if delta == 0:
        return
    if delta > 0:
        insert_at = item_start + orig_n
        style_row = item_start + orig_n + style_source_offset
        insert_rows_with_style(ws, insert_at, delta, style_row)
    else:
        delete_at = item_start + target_n
        delete_rows(ws, delete_at, -delta)


def _write_ci(wb, ctx: DocContext):
    ws = wb["CI"]
    clean_external_refs(ws)

    n = len(ctx.detail_lines)
    _set_row_count(ws, CI_ITEM_START, CI_ORIG_N, n)
    last_item_row = CI_ITEM_START + n - 1

    # ---- header block ----
    ws["A6"] = ctx.buyer_company
    ws["A7"] = ctx.buyer_address1
    ws["A8"] = f"{ctx.buyer_city_state}, "
    ws["A9"] = f"{ctx.buyer_country}, {ctx.buyer_zip}"

    ws["D6"] = ctx.buyer_company
    ws["D7"] = ctx.buyer_attn
    ws["D8"] = ctx.buyer_address1
    ws["D9"] = f"{ctx.buyer_city_state}, {ctx.buyer_country}, {ctx.buyer_zip}"
    ws["D11"] = ctx.buyer_phone
    ws["D12"] = ctx.buyer_email

    ws["J6"] = ctx.invoice_title
    ws["J7"] = ctx.actual_ship_date
    ws["J8"] = ctx.po_name
    ws["J9"] = ctx.po_header
    ws["J10"] = ctx.currency
    ws["J11"] = ctx.po_number

    # ---- item rows ----
    total_amount = 0.0
    for i, item in enumerate(ctx.detail_lines):
        r = CI_ITEM_START + i
        ws.cell(row=r, column=1, value=item.style_name)   # A
        ws.cell(row=r, column=2, value=item.style_no)      # B
        ws.cell(row=r, column=3, value=item.hts_code)       # C
        ws.cell(row=r, column=4, value=item.content_en)      # D
        ws.cell(row=r, column=5, value=item.color)            # E
        ws.cell(row=r, column=6, value=item.size)              # F
        ws.cell(row=r, column=7, value=item.gender)             # G
        ws.cell(row=r, column=8, value=item.qty)                 # H
        ws.cell(row=r, column=9, value=item.unit_price)           # I
        ws.cell(row=r, column=10, value=f"=H{r}*I{r}")              # J
        ws.cell(row=r, column=12, value=item.vn_name)                # L
        ws.cell(row=r, column=13, value=item.vn_brand)                # M
        ws.cell(row=r, column=14, value=item.vn_purpose)                # N
        total_amount += item.qty * item.unit_price

    # ---- footer ----
    o = CI_OFFSETS
    total_row = last_item_row + o["TOTAL"]
    ws.cell(row=total_row, column=1, value="TOTAL")
    ws.cell(row=total_row, column=8, value=f"=SUM(H{CI_ITEM_START}:H{last_item_row})")
    ws.cell(row=total_row, column=10, value=f"=SUM(J{CI_ITEM_START}:J{last_item_row})")

    say_row = last_item_row + o["SAY_TOTAL"]
    ws.cell(row=say_row, column=1, value=say_total_usd(total_amount))

    ws.cell(row=last_item_row + o["DESC"], column=2, value=ctx.description_of_goods)
    ws.cell(row=last_item_row + o["MARKS"], column=2, value="As per packing list")
    ws.cell(row=last_item_row + o["PRODUCT_TYPE"], column=2, value=ctx.product_type_note)
    ws.cell(row=last_item_row + o["COUNTRY"], column=2, value=ctx.country_of_origin)
    ws.cell(row=last_item_row + o["SHIPPED_BY"], column=2, value=ctx.carrier)
    ws.cell(row=last_item_row + o["AWB"], column=2, value=ctx.awb_no)

    return total_amount


def _write_pl(wb, ctx: DocContext):
    ws = wb["PL"]
    clean_external_refs(ws)

    # The example's own footer (below the item table) has an internal
    # inconsistency -- some SUM ranges cover only part of the item block,
    # a leftover from when that one historical shipment was packed into
    # several cartons. We keep the item table's styling exactly, but
    # rebuild a clean single-carton footer rather than propagate that
    # bug. Grab the ORIGINAL footer rows' styling first (bold "TOTAL:"
    # row look) so our replacement still matches the template visually.
    total_style = snapshot_row_style(ws, PL_ITEM_START + PL_ORIG_N + 2, 1, 18)  # orig row 66
    note_style = snapshot_row_style(ws, PL_ITEM_START + PL_ORIG_N + 4, 1, 18)   # orig row 68

    # strip the template's own item-block merges (the carton-grouping
    # cells) BEFORE resizing the block -- unmerging after insert/delete
    # has shifted things is unreliable at the block's edges.
    # (widened past the item block's nominal end: a couple of the
    # template's own merges run one row past it -- unmerge by overlap,
    # not strict containment, so nothing is left half-merged.)
    footer_zone_end = PL_ITEM_START + PL_ORIG_N + 6
    for rng in list(ws.merged_cells.ranges):
        if rng.max_row >= PL_ITEM_START and rng.min_row <= footer_zone_end:
            ws.unmerge_cells(str(rng))

    n = len(ctx.detail_lines)
    _set_row_count(ws, PL_ITEM_START, PL_ORIG_N, n)
    last_item_row = PL_ITEM_START + n - 1

    # wipe any leftover old footer content that may have shifted into the
    # space right after the (possibly resized) item block -- see comment
    # above about the original footer being partly unreliable.
    for r in range(last_item_row + 1, last_item_row + 7):
        clear_row_values(ws, r, 1, 18)

    ws["A1"] = "=CI!A1"
    ws["A2"] = "=CI!A2"
    ws["J6"] = ctx.invoice_title
    ws["O6"] = "=CI!J7"
    ws["O7"] = ctx.po_number
    ws["E7"] = ctx.ship_country_label

    ordered = _carton_ordered(ctx.detail_lines)
    carton_by_no, default_carton = _carton_lookup(ctx.cartons)

    for row, orig_idx, item in [(PL_ITEM_START + i, oi, it) for i, (oi, it) in enumerate(ordered)]:
        ci_row = CI_ITEM_START + orig_idx
        ws.cell(row=row, column=5, value=f"=CI!B{ci_row}")   # E style no
        ws.cell(row=row, column=6, value=item.style_name)      # F
        ws.cell(row=row, column=7, value=f"=CI!E{ci_row}")       # G color
        ws.cell(row=row, column=8, value=f"=CI!F{ci_row}")        # H size
        ws.cell(row=row, column=9, value=item.qty)                  # I total qty
        ws.cell(row=row, column=10, value=item.net_weight_kg)         # J N.W. per piece

    blocks = _carton_blocks(ordered, PL_ITEM_START)
    for carton_no, b_start, b_end, _rows in blocks:
        carton = carton_by_no.get(carton_no, default_carton)

        ws.merge_cells(f"A{b_start}:A{b_end}")
        ws.cell(row=b_start, column=1, value=carton_no)  # C/NO.

        ws.merge_cells(f"D{b_start}:D{b_end}")
        ws.cell(row=b_start, column=4, value=1)  # CTNS -- this block IS one carton

        ws.merge_cells(f"K{b_start}:K{b_end}")
        ws.cell(row=b_start, column=11, value=f"=SUMPRODUCT(I{b_start}:I{b_end},J{b_start}:J{b_end})")
        ws.merge_cells(f"L{b_start}:L{b_end}")
        ws.cell(row=b_start, column=12, value=f"=K{b_start}+0.5")
        ws.merge_cells(f"M{b_start}:M{b_end}")
        ws.cell(row=b_start, column=13, value=carton.l_cm)
        ws.merge_cells(f"N{b_start}:N{b_end}")
        ws.cell(row=b_start, column=14, value=carton.w_cm)
        ws.merge_cells(f"O{b_start}:O{b_end}")
        ws.cell(row=b_start, column=15, value=carton.h_cm)
        ws.merge_cells(f"Q{b_start}:Q{b_end}")
        ws.cell(row=b_start, column=17,
                value=f"=(M{b_start}/100)*(N{b_start}/100)*(O{b_start}/100)*D{b_start}")

    n_cartons = len(blocks)
    total_row = last_item_row + PL_TOTAL_OFFSET
    paint_row_style(ws, total_row, total_style)
    ws.cell(row=total_row, column=1, value="TOTAL:")
    # SUM() over a merged block only "sees" the value once (it lives in the
    # block's top-left cell), so a plain SUM across the whole item range
    # correctly adds up one number per carton regardless of how many
    # cartons there are.
    ws.cell(row=total_row, column=4, value=f"=SUM(D{PL_ITEM_START}:D{last_item_row})")
    ws.cell(row=total_row, column=9, value=f"=SUM(I{PL_ITEM_START}:I{last_item_row})")
    ws.cell(row=total_row, column=11, value=f"=SUM(K{PL_ITEM_START}:K{last_item_row})")
    ws.cell(row=total_row, column=12, value=f"=SUM(L{PL_ITEM_START}:L{last_item_row})")
    ws.cell(row=total_row, column=17, value=f"=SUM(Q{PL_ITEM_START}:Q{last_item_row})")

    note_row = last_item_row + PL_NOTE_OFFSET
    paint_row_style(ws, note_row, note_style)
    ws.cell(row=note_row, column=1, value="TOTAL:")
    ws.cell(row=note_row, column=4, value=f"{n_cartons} CARTON{'S' if n_cartons != 1 else ''} ONLY.")


def _write_invoice(wb, ctx: DocContext):
    ws = wb["INVOICE "]

    n = len(ctx.style_lines)
    _set_row_count(ws, INV_ITEM_START, INV_ORIG_N, n)
    last_item_row = INV_ITEM_START + n - 1
    # the template has a stray leftover value right after the item table
    # (row 60, "1") which is not part of the real layout -- clear it.
    clear_row_values(ws, last_item_row + 1, 1, 13)

    ws["H3"] = ctx.invoice_date
    ws["F3"] = ctx.invoice_title
    ws["C17"] = ctx.final_destination_country
    ws["A20"] = ctx.carrier
    ws["C20"] = ctx.sailing_date
    ws["F11"] = ctx.buyer_company
    ws["F12"] = f"{ctx.buyer_address1}\n{ctx.buyer_city_state}, {ctx.buyer_country}\n{ctx.buyer_zip}"

    total_amount = 0.0
    for i, item in enumerate(ctx.style_lines):
        r = INV_ITEM_START + i
        ws.cell(row=r, column=1, value=i + 1)                 # A No.
        ws.cell(row=r, column=2, value=item.hts_code)           # B HS code
        ws.cell(row=r, column=3, value=item.style_no)             # C style no
        ws.cell(row=r, column=4, value=item.style_name)             # D description
        ws.cell(row=r, column=5, value=ctx.po_number)                 # E PO#
        ws.cell(row=r, column=6, value=item.qty)                       # F qty
        ws.cell(row=r, column=7, value=item.unit_price)                 # G FOB price
        ws.cell(row=r, column=8, value=f"=F{r}*G{r}")                     # H amount
        total_amount += item.qty * item.unit_price

    o = INV_OFFSETS
    total_row = last_item_row + o["TOTAL"]
    ws.cell(row=total_row, column=2, value="TOTAL:")
    ws.cell(row=total_row, column=6, value=f"=SUM(F{INV_ITEM_START}:F{last_item_row})")
    ws.cell(row=total_row, column=8, value=f"=SUM(H{INV_ITEM_START}:H{last_item_row})")

    return total_amount


def _write_invoice_cmp(wb, ctx: DocContext):
    ws = wb["INVOICE CMP"]

    n = len(ctx.style_lines)
    _set_row_count(ws, CMP_ITEM_START, CMP_ORIG_N, n)
    last_item_row = CMP_ITEM_START + n - 1
    clear_row_values(ws, last_item_row + 1, 1, 11)

    ws["H3"] = ctx.invoice_date
    ws["F3"] = ctx.invoice_title
    ws["C17"] = ctx.final_destination_country
    ws["A20"] = ctx.carrier
    ws["C20"] = ctx.sailing_date
    ws["F11"] = ctx.buyer_company
    ws["F12"] = f"{ctx.buyer_address1}\n{ctx.buyer_city_state}, {ctx.buyer_country}\n{ctx.buyer_zip}"

    inv_sheet_ref = "'INVOICE '"  # sheet name has a trailing space, as in the source file
    for i in range(n):
        r = CMP_ITEM_START + i
        ws.cell(row=r, column=1, value=i + 1)
        ws.cell(row=r, column=2, value=f"={inv_sheet_ref}!B{r}")
        ws.cell(row=r, column=3, value=f"={inv_sheet_ref}!C{r}")
        ws.cell(row=r, column=4, value=f"={inv_sheet_ref}!D{r}")
        ws.cell(row=r, column=5, value=f"={inv_sheet_ref}!E{r}")
        ws.cell(row=r, column=6, value=f"={inv_sheet_ref}!F{r}")
        ws.cell(row=r, column=7, value=f"={inv_sheet_ref}!G{r}/3")
        ws.cell(row=r, column=8, value=f"=F{r}*G{r}")

    o = CMP_OFFSETS
    total_row = last_item_row + o["TOTAL"]
    ws.cell(row=total_row, column=2, value="TOTAL:")
    ws.cell(row=total_row, column=6, value=f"=SUM(F{CMP_ITEM_START}:F{last_item_row})")
    ws.cell(row=total_row, column=8, value=f"=SUM(H{CMP_ITEM_START}:H{last_item_row})")


def _write_packing_list(wb, ctx: DocContext):
    ws = wb["PACKING LIST "]

    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= PACK_ITEM_START and rng.max_row <= PACK_ITEM_START + PACK_ORIG_N - 1:
            ws.unmerge_cells(str(rng))

    n = len(ctx.detail_lines)
    _set_row_count(ws, PACK_ITEM_START, PACK_ORIG_N, n)
    last_item_row = PACK_ITEM_START + n - 1

    ws["G3"] = ctx.invoice_date
    ws["E3"] = ctx.invoice_title
    ws["C17"] = ctx.final_destination_country
    ws["A20"] = "='INVOICE '!A20"
    ws["C20"] = ctx.sailing_date
    ws["E11"] = ctx.buyer_company
    ws["E12"] = f"{ctx.buyer_address1}\n{ctx.buyer_city_state}, {ctx.buyer_country}\n{ctx.buyer_zip}"

    ordered = _carton_ordered(ctx.detail_lines)
    carton_by_no, default_carton = _carton_lookup(ctx.cartons)

    for row, orig_idx, item in [(PACK_ITEM_START + i, oi, it) for i, (oi, it) in enumerate(ordered)]:
        ws.cell(row=row, column=2, value=item.style_no)   # B
        ws.cell(row=row, column=3, value=ctx.po_number)     # C PO#
        ws.cell(row=row, column=5, value=item.color)          # E
        ws.cell(row=row, column=6, value=item.size)            # F
        ws.cell(row=row, column=7, value=item.qty)               # G qty
        ws.cell(row=row, column=8, value=item.net_weight_kg)       # H N.W.
        ws.cell(row=row, column=9, value=f"=H{row}+0.012")           # I G.W.

    blocks = _carton_blocks(ordered, PACK_ITEM_START)
    for carton_no, b_start, b_end, _rows in blocks:
        carton = carton_by_no.get(carton_no, default_carton)
        l_in, w_in, h_in = carton.l_cm / 2.54, carton.w_cm / 2.54, carton.h_cm / 2.54

        ws.merge_cells(f"D{b_start}:D{b_end}")
        ws.cell(row=b_start, column=4, value=1)  # CTNS -- this block IS one carton
        ws.merge_cells(f"J{b_start}:J{b_end}")
        ws.cell(row=b_start, column=10, value=f"{l_in:.2f} × {w_in:.2f} × {h_in:.2f}")
        ws.merge_cells(f"K{b_start}:K{b_end}")
        ws.cell(row=b_start, column=11,
                value=f"={l_in:.4f}*0.0255*{w_in:.4f}*0.0255*{h_in:.4f}*0.0255*D{b_start}")

    o = PACK_OFFSETS
    total_row = last_item_row + o["TOTAL"]
    ws.cell(row=total_row, column=2, value="TOTAL")
    ws.cell(row=total_row, column=7, value=f"=SUM(G{PACK_ITEM_START}:G{last_item_row})")
    ws.cell(row=total_row, column=8, value=f"=SUM(H{PACK_ITEM_START}:H{last_item_row})")
    ws.cell(row=total_row, column=9, value=f"=SUM(I{PACK_ITEM_START}:I{last_item_row})")
    ws.cell(row=total_row, column=11, value=f"=SUM(K{PACK_ITEM_START}:K{last_item_row})")


def build_workbook(ctx: DocContext, templates_dir: str = "."):
    import os

    ci_pl_wb = openpyxl.load_workbook(os.path.join(templates_dir, CI_PL_TEMPLATE))
    inv_wb = openpyxl.load_workbook(os.path.join(templates_dir, INVOICE_TEMPLATE))

    out = openpyxl.Workbook()
    out.remove(out.active)

    copy_sheet_into(ci_pl_wb["CI"], out, "CI")
    copy_sheet_into(ci_pl_wb["PL"], out, "PL")
    copy_sheet_into(inv_wb["INVOICE "], out, "INVOICE ")
    copy_sheet_into(inv_wb["INVOICE CMP"], out, "INVOICE CMP")
    copy_sheet_into(inv_wb["PACKING LIST "], out, "PACKING LIST ")

    _write_ci(out, ctx)
    _write_pl(out, ctx)
    _write_invoice(out, ctx)
    _write_invoice_cmp(out, ctx)
    _write_packing_list(out, ctx)

    return out
