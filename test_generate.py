"""Quick end-to-end smoke test: regenerate the HLF27U001246 sample invoice
from the real DATA files and the style-master seed, and sanity-check the
result. Run with: python3 test_generate.py
"""
import sys
import datetime

sys.path.insert(0, ".")

from data_loader import load_order_recap, load_shipping_info, derive_invoice_title, derive_po_name
import style_master
from generator import DetailLine, DocContext, Carton, build_style_lines, build_workbook

DATA_DIR = "/home/claude/hoka_docs"

PO = "HLF27U001246"

recap = load_order_recap(f"{DATA_DIR}/63a3e760-DATA__HOKA_Order_Recap.xlsx")
ship = load_shipping_info(f"{DATA_DIR}/da405a09-DATA__HOKA_Shipping_Info.xlsx")
styles = style_master.load_csv_path("style_master_seed.csv")

items = recap.items_by_po[PO]
srec = ship[PO]

print(f"PO {PO}: {len(items)} SKU lines, region={recap.po_meta[PO]['region']}")

# split into 3 cartons (roughly by thirds) just to exercise the
# multi-carton path end-to-end; a real user would assign these in the UI.
n_items = len(items)
detail_lines = []
for idx, it in enumerate(items):
    sm = style_master.get(styles, it.style_no)
    carton_no = 1 if idx < n_items / 3 else (2 if idx < 2 * n_items / 3 else 3)
    detail_lines.append(DetailLine(
        style_no=it.style_no,
        style_name=it.style_name,
        hts_code=it.hts.get("US") or "",
        content_en=sm.content_en,
        color=it.colorway or it.color,
        size=it.size,
        gender=it.gender,
        qty=it.qty,
        unit_price=round(it.fob, 2),  # default = real FOB price; user edits in the UI if needed
        vn_name=sm.vn_name,
        vn_brand=sm.vn_brand,
        vn_purpose=sm.vn_purpose,
        net_weight_kg=0.2,
        carton_no=carton_no,
    ))

style_lines = build_style_lines(detail_lines)

ctx = DocContext(
    po_number=PO,
    invoice_title=derive_invoice_title(srec),
    po_name=derive_po_name(srec),
    po_header=srec["company_name"],
    currency="USD",
    actual_ship_date=datetime.date(2026, 8, 31),
    sailing_date=datetime.date(2026, 9, 4),
    invoice_date=datetime.date(2026, 8, 31),
    carrier=srec.get("courier_vendor") or "FEDEX",
    port_of_loading="HOCHIMINH, VIETNAM",
    final_destination_country=srec.get("country") or "United States",
    ship_country_label="US",
    buyer_company=srec["company_name"],
    buyer_attn=srec["attn"],
    buyer_address1=srec["address1"],
    buyer_city_state=srec["city_state"],
    buyer_country=srec["country"],
    buyer_zip=str(srec["zip"]),
    buyer_phone=srec["phone"],
    buyer_email=srec["email"],
    description_of_goods="APPAREL SAMPLES",
    product_type_note="SAMPLES OF NO COMMERCIAL VALUE; NOT FOR SALE; PRICE IS FOR CUSTOMS USE ONLY.",
    country_of_origin="VIETNAM",
    cartons=[
        Carton(1, 60, 39, 30),
        Carton(2, 55, 35, 28),
        Carton(3, 50, 30, 25),
    ],
    detail_lines=detail_lines,
    style_lines=style_lines,
)

wb = build_workbook(ctx, templates_dir=".")
out_path = f"{PO}.xlsx"
wb.save(out_path)
print("saved", out_path)
print("sheets:", wb.sheetnames)
