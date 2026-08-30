"""
HOKA 샘플 선적서류 생성기 (CL/PL, INVOICE, INVOICE CMP, PACKING LIST)

Streamlit web app -- upload the two data files (Order Recap, Shipping
Info), pick a PO / invoice number, review & adjust the line items, and
download one combined 5-sheet Excel workbook named after the invoice
number. See README.md for the full design notes and limitations.
"""
import io
import datetime

import streamlit as st
import pandas as pd

from data_loader import load_order_recap, load_shipping_info, derive_invoice_title, derive_po_name
import style_master as sm
from generator import DetailLine, DocContext, Carton, build_style_lines, build_workbook

st.set_page_config(page_title="HOKA 선적서류 생성기", layout="wide")

DEFAULT_PRODUCT_TYPE_NOTE = "SAMPLES OF NO COMMERCIAL VALUE; NOT FOR SALE; PRICE IS FOR CUSTOMS USE ONLY."
DEFAULT_DESCRIPTION = "APPAREL SAMPLES"


def _init_state():
    ss = st.session_state
    ss.setdefault("recap", None)
    ss.setdefault("shipping", None)
    ss.setdefault("styles", {})
    ss.setdefault("styles_loaded_from", "seed")


_init_state()

st.title("HOKA 샘플 선적서류 생성기")
st.caption("CL(CI) · PL · INVOICE · INVOICE CMP · PACKING LIST 를 한 번에 생성합니다.")

with st.sidebar:
    st.header("1. 데이터 업로드")
    recap_file = st.file_uploader("Order Recap (xlsx)", type=["xlsx"], key="recap_upload")
    ship_file = st.file_uploader("Shipping Info (xlsx)", type=["xlsx"], key="ship_upload")

    if recap_file is not None:
        st.session_state.recap = load_order_recap(recap_file)
    if ship_file is not None:
        st.session_state.shipping = load_shipping_info(ship_file)

    st.divider()
    st.header("2. 스타일 마스터")
    st.caption("스타일번호별 Content(원단함량)/베트남어 품명 등. 처음 업로드하는 파일이 없으면 예시 데이터로 시작합니다.")
    style_file = st.file_uploader("스타일 마스터 파일 불러오기 (csv)", type=["csv"], key="style_upload")
    if style_file is not None:
        st.session_state.styles = sm.load_csv_bytes(style_file.read())
        st.session_state.styles_loaded_from = "upload"
    elif not st.session_state.styles:
        try:
            st.session_state.styles = sm.load_csv_path("style_master_seed.csv")
            st.session_state.styles_loaded_from = "seed"
        except FileNotFoundError:
            st.session_state.styles = {}

    st.caption(f"현재 {len(st.session_state.styles)}개 스타일 등록됨 ({st.session_state.styles_loaded_from})")
    st.download_button(
        "현재 스타일 마스터 다운로드",
        data=sm.to_csv_bytes(st.session_state.styles),
        file_name="style_master.csv",
        mime="text/csv",
        use_container_width=True,
    )

recap = st.session_state.recap
shipping = st.session_state.shipping

if recap is None or shipping is None:
    st.info("왼쪽에서 Order Recap과 Shipping Info 파일을 업로드하면 시작할 수 있습니다.")
    st.stop()

# ---------------------------------------------------------------------
# PO selection
# ---------------------------------------------------------------------
available_pos = sorted(
    po for po, items in recap.items_by_po.items() if items and po in shipping
)
if not available_pos:
    st.error("수량이 있고 Shipping Info에도 등록된 PO#를 찾지 못했습니다. 파일을 확인해주세요.")
    st.stop()

st.header("1. 인보이스(PO#) 선택")
po = st.selectbox("PO#", available_pos, format_func=lambda p: f"{p}  ({len(recap.items_by_po[p])} 라인)")

items = recap.items_by_po[po]
srec = shipping[po]
meta = recap.po_meta.get(po, {})

st.write(f"**{srec.get('company_name','')}** · {meta.get('region','')} · {srec.get('invoice_ref','')}")

# ---------------------------------------------------------------------
# Header fields (all editable -- these are the "decide by hand" fields)
# ---------------------------------------------------------------------
st.header("2. 서류 상단 정보 확인/수정")
c1, c2, c3 = st.columns(3)
with c1:
    invoice_date = st.date_input("Invoice Date (No. & date of invoice)", value=datetime.date(2026, 8, 31))
    actual_ship_date = st.date_input("Actual Ship Date", value=datetime.date(2026, 8, 31))
with c2:
    sailing_date = st.date_input("Sailing on or about (ETD)", value=datetime.date(2026, 9, 4))
    carrier = st.text_input("Carrier / Shipped by", value=srec.get("courier_vendor") or "FEDEX")
with c3:
    final_dest_country = st.text_input("Final destination", value=srec.get("country") or "United States")
    awb_no = st.text_input("AWB#", value="")

st.subheader("카톤 정보")
st.caption(
    "카톤이 여러 개면 아래 표에 행을 추가하고, 품목 표의 '카톤 번호' 칸에 각 품목이 어느 카톤에 "
    "들어가는지 적어주세요 (몇 번째 줄에 적든 상관없이, PL/PACKING LIST에서는 자동으로 같은 "
    "카톤 번호끼리 모아서 보여줍니다). CI/INVOICE 시트의 품목 순서에는 영향을 주지 않습니다."
)
cartons_df = pd.DataFrame([{"carton_no": 1, "l_cm": 60.0, "w_cm": 39.0, "h_cm": 30.0}])
cartons_edited = st.data_editor(
    cartons_df,
    use_container_width=True,
    num_rows="dynamic",
    column_config={
        "carton_no": st.column_config.NumberColumn("카톤 번호", step=1, min_value=1),
        "l_cm": st.column_config.NumberColumn("L (cm)"),
        "w_cm": st.column_config.NumberColumn("W (cm)"),
        "h_cm": st.column_config.NumberColumn("H (cm)"),
    },
    key=f"cartons_{po}",
)

description_of_goods = st.text_input("Description of goods", value=DEFAULT_DESCRIPTION)
product_type_note = st.text_area("Product type note", value=DEFAULT_PRODUCT_TYPE_NOTE, height=60)

st.caption(
    "위 항목들은 데이터 파일에 없는, 그때그때 결정되는 값이라 자동 계산하지 않고 항상 직접 입력/확인하도록 되어 있습니다"
    "(출고일이 바뀌거나 카톤 규격이 달라지는 경우 등)."
)

# ---------------------------------------------------------------------
# Line items editor
# ---------------------------------------------------------------------
st.header("3. 품목 확인/수정")
st.caption(
    "Unit Price 기본값은 Order Recap의 실제 FOB 단가입니다. CL(세관 신고)에 다른 금액을 쓰실 경우 "
    "이 표에서 직접 값을 바꿔주세요 -- 자동으로 깎는 계산은 하지 않습니다."
)

rows = []
for it in items:
    info = sm.get(st.session_state.styles, it.style_no)
    rows.append(
        {
            "style_no": it.style_no,
            "style_name": it.style_name,
            "color": it.colorway or it.color,
            "size": it.size,
            "gender": it.gender,
            "qty": it.qty,
            "hts_us": it.hts.get("US") or "",
            "unit_price": round(it.fob, 2),
            "content_en": info.content_en,
            "vn_name": info.vn_name,
            "vn_brand": info.vn_brand,
            "vn_purpose": info.vn_purpose,
            "net_weight_kg": 0.2,
            "carton_no": 1,
        }
    )

df = pd.DataFrame(rows)
edited = st.data_editor(
    df,
    use_container_width=True,
    height=480,
    num_rows="fixed",
    column_config={
        "style_no": st.column_config.TextColumn("Style No.", disabled=True),
        "style_name": st.column_config.TextColumn("Style Name", disabled=True),
        "color": st.column_config.TextColumn("Color", disabled=True),
        "size": st.column_config.TextColumn("Size", disabled=True),
        "gender": st.column_config.TextColumn("Gender", disabled=True),
        "qty": st.column_config.NumberColumn("Qty", disabled=True),
        "hts_us": st.column_config.TextColumn("HTS (US)"),
        "unit_price": st.column_config.NumberColumn("Unit Price (USD)", format="%.2f"),
        "content_en": st.column_config.TextColumn("Content (영문 원단함량)", width="large"),
        "vn_name": st.column_config.TextColumn("Tên hàng (VN)"),
        "vn_brand": st.column_config.TextColumn("Nhãn hiệu"),
        "vn_purpose": st.column_config.TextColumn("Mục đích"),
        "net_weight_kg": st.column_config.NumberColumn("N.W./pc (kg)", format="%.3f"),
        "carton_no": st.column_config.NumberColumn("카톤 번호", step=1, min_value=1),
    },
    key=f"editor_{po}",
)

carton_nos_used = sorted(set(edited["carton_no"].astype(int)))
carton_nos_defined = set(cartons_edited["carton_no"].astype(int)) if len(cartons_edited) else set()
missing_cartons = [c for c in carton_nos_used if c not in carton_nos_defined]
if missing_cartons:
    st.warning(
        f"품목 표에서 쓰인 카톤 번호 {missing_cartons} 가 위 카톤 정보 표에 없습니다. "
        "가장 첫 번째 카톤 규격이 대신 사용됩니다 -- 위 표에 행을 추가해주세요."
    )

new_styles_count = 0
for _, r in edited.iterrows():
    existing = st.session_state.styles.get(r["style_no"])
    if existing is None or (
        existing.content_en != r["content_en"]
        or existing.vn_name != r["vn_name"]
        or existing.vn_brand != r["vn_brand"]
        or existing.vn_purpose != r["vn_purpose"]
    ):
        sm.upsert(
            st.session_state.styles,
            sm.StyleInfo(
                style_no=r["style_no"],
                content_en=r["content_en"],
                vn_name=r["vn_name"],
                vn_brand=r["vn_brand"],
                vn_purpose=r["vn_purpose"],
            ),
        )
        new_styles_count += 1

if new_styles_count:
    st.caption(f"스타일 마스터에 {new_styles_count}건 반영됨 (왼쪽에서 다운로드해 보관하세요).")

missing_content = edited[edited["content_en"].fillna("") == ""]
if len(missing_content):
    st.warning(
        f"{len(missing_content)}개 라인에 Content(원단함량)가 비어 있습니다: "
        + ", ".join(sorted(set(missing_content['style_no'])))
    )

# ---------------------------------------------------------------------
# Generate
# ---------------------------------------------------------------------
st.header("4. 서류 생성")

if st.button("5개 시트 통합 파일 생성", type="primary"):
    detail_lines = [
        DetailLine(
            style_no=r["style_no"],
            style_name=r["style_name"],
            hts_code=r["hts_us"],
            content_en=r["content_en"] or "",
            color=r["color"],
            size=r["size"],
            gender=r["gender"],
            qty=int(r["qty"]),
            unit_price=float(r["unit_price"]),
            vn_name=r["vn_name"] or "",
            vn_brand=r["vn_brand"] or "HOKA",
            vn_purpose=r["vn_purpose"] or "Hàng mẫu",
            net_weight_kg=float(r["net_weight_kg"]),
            carton_no=int(r["carton_no"]),
        )
        for _, r in edited.iterrows()
    ]
    style_lines = build_style_lines(detail_lines)
    cartons = [
        Carton(int(r["carton_no"]), float(r["l_cm"]), float(r["w_cm"]), float(r["h_cm"]))
        for _, r in cartons_edited.iterrows()
    ] or [Carton(1, 60, 39, 30)]

    ctx = DocContext(
        po_number=po,
        invoice_title=derive_invoice_title(srec),
        po_name=derive_po_name(srec),
        po_header=srec.get("company_name") or "",
        currency="USD",
        actual_ship_date=actual_ship_date,
        sailing_date=sailing_date,
        invoice_date=invoice_date,
        carrier=carrier,
        port_of_loading="HOCHIMINH, VIETNAM",
        final_destination_country=final_dest_country,
        ship_country_label=(meta.get("region") or ""),
        buyer_company=srec.get("company_name") or "",
        buyer_attn=srec.get("attn") or "",
        buyer_address1=srec.get("address1") or "",
        buyer_city_state=srec.get("city_state") or "",
        buyer_country=srec.get("country") or "",
        buyer_zip=str(srec.get("zip") or ""),
        buyer_phone=srec.get("phone") or "",
        buyer_email=srec.get("email") or "",
        description_of_goods=description_of_goods,
        product_type_note=product_type_note,
        country_of_origin="VIETNAM",
        cartons=cartons,
        detail_lines=detail_lines,
        style_lines=style_lines,
        awb_no=awb_no,
    )

    wb = build_workbook(ctx, templates_dir=".")
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    st.success("생성 완료!")
    st.download_button(
        f"{po}.xlsx 다운로드",
        data=buf,
        file_name=f"{po}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
