import streamlit as st
import pandas as pd
import math
from datetime import datetime

st.set_page_config(
    page_title="Laporan JFK",
    layout="wide"
)

# =====================================================
# CONFIG
# =====================================================

MASTER_FILE = "master_sku.csv"
BUNDLING_FILE = "bundling.xlsx"

SPECIAL_BUNDLES = [
    "BUNDLING TAS 150K",
    "BUNDLING TAS ANAK 250K",
    "BUNDLING TAS REMAJA 250K"
]

# =====================================================
# HELPERS
# =====================================================

def rupiah(x):
    return f"Rp. {int(round(x)):,.0f}".replace(",", ".")

def safe_numeric(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)

# =====================================================
# LOAD MASTER
# =====================================================

@st.cache_data
def load_master():
    df = pd.read_csv(MASTER_FILE)
    df["SKU"] = df["SKU"].astype(str).str.strip()
    return df

@st.cache_data
def load_bundle():
    return pd.read_excel(BUNDLING_FILE)

# =====================================================
# APP
# =====================================================

st.title("📚 Generator Laporan JFK")

trx_file = st.file_uploader(
    "Upload CSV Transaksi",
    type=["csv"]
)

if trx_file:

    master = load_master()
    bundle_master = load_bundle()

    trx = pd.read_csv(trx_file)
    
    if "SKU" in trx.columns:
        trx["SKU"] = trx["SKU"].astype(str).str.strip()

    # 1. Hitung TOTAL dasar (Net Sales + Tax) per baris item
    trx["TOTAL_NET"] = safe_numeric(trx["Net Sales"]) + safe_numeric(trx["Tax"])
    
    # ==========================================
    # VOUCHER MASUK KE OMZET BRAND
    # ==========================================

    trx["Voucher_Allocated"] = 0.0

    for receipt, grp in trx.groupby("Receipt Number"):

        voucher_receipt = 0

        discount_text = " ".join(
            grp["Discount Applied"]
            .fillna("")
            .astype(str)
            .tolist()
        )

        if "Voucher ERL 100K".lower() in discount_text.lower():
            voucher_receipt += 100000

        if "Voucher KOL 500K JAKFAIR 2026".lower() in discount_text.lower():
            voucher_receipt += 500000

        custom_rows = grp[
            grp["Discount Applied"]
            .astype(str)
            .str.contains(
                "DISKON CUSTOM",
                case=False,
                na=False
            )
        ]

        if len(custom_rows) > 0:

            custom_discount = abs(
                safe_numeric(
                    custom_rows["Discounts"]
                ).sum()
            )

            custom_voucher = (
                round(custom_discount / 100000)
                * 100000
            )

            voucher_receipt += custom_voucher

        if voucher_receipt > 0:

            total_sales = (
                safe_numeric(grp["Net Sales"]) +
                safe_numeric(grp["Tax"])
            ).sum()

            if total_sales > 0:

                proporsi = (
                    (
                        safe_numeric(grp["Net Sales"]) +
                        safe_numeric(grp["Tax"])
                    )
                    / total_sales
                )

                trx.loc[
                    grp.index,
                    "Voucher_Allocated"
                ] = proporsi * voucher_receipt

    trx["TOTAL"] = (
        trx["TOTAL_NET"] +
        trx["Voucher_Allocated"]
    )

    # ==========================================
    # PAYMENT
    # ==========================================

    payment = trx["Payment Method"].astype(str).str.lower()

    cash = trx.loc[payment == "cash", "TOTAL_NET"].sum()
    card = trx.loc[payment != "cash", "TOTAL_NET"].sum()

    # ==========================================
    # VOUCHER SUMMARY
    # ==========================================
    
    voucher_total = trx["Voucher_Allocated"].sum()

    # ==========================================
    # MERGE MASTER
    # ==========================================

    trx = trx.merge(
        master[["SKU", "Brand Name", "Category", "Basic - Price"]],
        on="SKU",
        how="left",
        suffixes=("", "_MASTER")
    )

    # ==========================================
    # CATEGORY SPLITTING
    # ==========================================

    item_names = trx["Items"].astype(str).str.lower()
    
    brand_trx = trx["Brand"].astype(str).str.lower() if "Brand" in trx.columns else pd.Series("", index=trx.index)
    brand_master = trx["Brand Name"].astype(str).str.lower() if "Brand Name" in trx.columns else pd.Series("", index=trx.index)
    
    category_masters = trx["Category_MASTER"].astype(str).str.lower()

    merchandise = trx[category_masters.str.contains("merchandise", na=False)]
    suma = trx[brand_trx.str.contains("suma", na=False) | brand_master.str.contains("suma", na=False)]
    erlass = trx[brand_trx.str.contains("erlass", na=False) | brand_master.str.contains("erlass", na=False)]

    is_2madison = (
        brand_trx.str.contains("madison", na=False) | 
        brand_master.str.contains("madison", na=False) | 
        item_names.str.contains("madison", na=False)
    )
    twomadison = trx[is_2madison]

    excluded_idx = merchandise.index.union(suma.index).union(erlass.index).union(twomadison.index)
    erlangga = trx.drop(excluded_idx, errors="ignore")

    # ==========================================
    # SUMMARY FUNCTION
    # ==========================================

    def get_summary(df):
        qty = safe_numeric(df["Quantity"]).sum()
        total = safe_numeric(df["TOTAL"]).sum()
        return qty, total

    qty_erlangga, total_erlangga = get_summary(erlangga)
    qty_suma, total_suma = get_summary(suma)
    qty_merch, total_merch = get_summary(merchandise)
    qty_erlass, total_erlass = get_summary(erlass)
    qty_2madison, total_2madison = get_summary(twomadison)

    # ==========================================
    # SPECIAL BUNDLE REPORT
    # ==========================================

    bundle_report = []

    for bundle_name in SPECIAL_BUNDLES:
        b = trx[trx["Items"].astype(str).str.upper() == bundle_name.upper()]
        if len(b) > 0:
            qty = safe_numeric(b["Quantity"]).sum()
            total = safe_numeric(b["TOTAL"]).sum()
            bundle_report.append({
                "name": bundle_name,
                "qty": qty,
                "total": total
            })

    # ==========================================
    # TRANSAKSI
    # ==========================================

    transaksi = trx["Receipt Number"].nunique()
    customer = math.ceil(transaksi * 1.2)

    # ==========================================
    # DATE FORMATTING (MM/DD/YYYY & INDONESIAN DAY)
    # ==========================================

    try:
        # Membaca format MM/DD/YYYY secara eksplisit
        tgl = pd.to_datetime(trx["Date"].iloc[0], format="%m/%d/%Y", errors="coerce")
        if pd.isna(tgl):
            # Fallback otomatis jika ada variasi format di baris lain
            tgl = pd.to_datetime(trx["Date"].iloc[0], errors="coerce")
            
        hari_indo = {
            "Monday": "Senin", "Tuesday": "Selasa", "Wednesday": "Rabu", 
            "Thursday": "Kamis", "Friday": "Jumat", "Saturday": "Sabtu", "Sunday": "Minggu"
        }
        bulan_indo = {
            1: "Januari", 2: "Februari", 3: "Maret", 4: "April", 5: "Mei", 6: "Juni",
            7: "Juli", 8: "Agustus", 9: "September", 10: "Oktober", 11: "November", 12: "Desember"
        }
        
        nama_hari = hari_indo.get(tgl.strftime("%A"), "")
        nama_bulan = bulan_indo.get(tgl.month, "")
        
        tanggal_text = f"{nama_hari} {tgl.day} {nama_bulan} {tgl.year}"
    except:
        tanggal_text = "-"

    # ==========================================
    # TOTAL PENJUALAN
    # ==========================================

    total_penjualan = total_erlangga + total_suma + total_merch + total_erlass + total_2madison

    # ==========================================
    # OUTPUT WA
    # ==========================================

    laporan = f"""Semangat pagi
Bapak Willy ysh,
Bapak Adriansyah ysh,
Bapak Sigit ysh,

Berikut kami sampaikan closing Pameran Jakarta Fair Kemayoran hari {tanggal_text} dengan total penjualan sebagai berikut:

Cash : {rupiah(cash)}
Card : {rupiah(card)}
Voucher (sudah masuk omzet brand) : {rupiah(voucher_total)}

Qty Buku Erlangga : {int(qty_erlangga)} exp
Total : {rupiah(total_erlangga)}

Qty Suma : {int(qty_suma)} pcs
Total : {rupiah(total_suma)}

Qty Merchandise Erlangga : {int(qty_merch)} pcs
Total : {rupiah(total_merch)}

Qty Erlass : {int(qty_erlass)} pcs
Total : {rupiah(total_erlass)}

Qty 2MADISON : {int(qty_2madison)} pcs
Total : {rupiah(total_2madison)}
"""

    if len(bundle_report) > 0:
        laporan += "\nPenjualan Bundling:\n"
        for item in bundle_report:
            laporan += f"""
{item['name']}
Qty : {int(item['qty'])} Paket
Total : {rupiah(item['total'])}
"""

    laporan += f"""
Total penjualan Erlangga, Suma, Merchandise, Erlass, 2MADISON :
{rupiah(total_penjualan)}

Transaksi : {transaksi}
Customer : {customer}

Demikian
Terima kasih
"""

    st.text_area(
        "Hasil Siap Copy WhatsApp",
        laporan,
        height=600
    )
