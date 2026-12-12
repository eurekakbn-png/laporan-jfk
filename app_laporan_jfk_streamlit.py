from __future__ import annotations

import io
import math
import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont

# ============================================================
# KONFIGURASI
# ============================================================

APP_TITLE = "Olah Data Top 20 Produk Terlaris (Moka POS)"
BUNDLING_FILE = Path(__file__).with_name("bundling.xlsx")

MOKA_COLUMNS = [
    "Outlet", "Receipt Number", "Date", "Time", "Category", "Brand",
    "Items", "Variant", "SKU", "Quantity", "Modifier Applied",
    "Discount Applied", "Gross Sales", "Discounts", "Refunds",
    "Net Sales", "Gratuity", "Tax", "Sales Type", "Collected By",
    "Served By", "Customer", "Payment Method", "Event Type",
    "Reason of Refund",
]

NUMERIC_COLUMNS = [
    "Quantity", "Gross Sales", "Discounts", "Refunds", "Net Sales",
    "Gratuity", "Tax", "Customer",
]

CANCEL_EVENT_TYPES = {
    "cancel", "cancelled", "canceled", "void", "voided", "cancel/void",
}

KNOWN_BRANDS = {
    "ERLANGGA MAHAMERU",
    "SUMA ALPHA INDONESIA",
}

# ============================================================
# UTILITAS
# ============================================================


def as_number(value: Any) -> float:
    """Konversi angka Moka menjadi float dengan aman."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    text = str(value).strip()
    if not text:
        return 0.0
    # Format ekspor Moka pada contoh menggunakan titik desimal.
    text = text.replace("Rp", "").replace(" ", "")
    try:
        return float(text)
    except ValueError:
        # Cadangan untuk angka format Indonesia, mis. 1.234,56.
        text = text.replace(".", "").replace(",", ".")
        try:
            return float(text)
        except ValueError:
            return 0.0


def rupiah(value: float) -> str:
    return f"Rp{value:,.0f}".replace(",", ".")


def rupiah_wa(value: float) -> str:
    """Format Rupiah untuk pesan WhatsApp, dengan spasi setelah Rp."""
    return f"Rp {value:,.0f}".replace(",", ".")


INDONESIAN_MONTHS = {
    1: "Januari", 2: "Februari", 3: "Maret", 4: "April",
    5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus",
    9: "September", 10: "Oktober", 11: "November", 12: "Desember",
}


def format_date_id(value) -> str:
    date_value = pd.Timestamp(value)
    return f"{date_value.day:02d} {INDONESIAN_MONTHS[date_value.month]} {date_value.year}"


def format_date_span(start_value, end_value) -> str:
    start = pd.Timestamp(start_value)
    end = pd.Timestamp(end_value)
    if start.date() == end.date():
        return format_date_id(start)
    if start.month == end.month and start.year == end.year:
        return f"{start.day:02d}-{end.day:02d} {INDONESIAN_MONTHS[end.month]} {end.year}"
    return f"{format_date_id(start)} - {format_date_id(end)}"


def normalize_text(series: pd.Series) -> pd.Series:
    return series.fillna("").astype(str).str.strip()


def parse_moka_dates(values: pd.Series) -> pd.Series:
    """Parse Moka dates row-by-row so mixed separators are supported.

    Moka exports may contain both DD/MM/YYYY and DD-MM-YYYY when multiple
    CSV reports are combined. Parsing the entire Series at once can cause
    pandas to infer one format and turn dates from the other format into NaT.
    """
    text_values = values.fillna("").astype(str).str.strip()
    parsed_lookup = {
        value: (
            pd.to_datetime(value, dayfirst=True, errors="coerce")
            if value else pd.NaT
        )
        for value in text_values.unique()
    }
    return pd.to_datetime(text_values.map(parsed_lookup), errors="coerce")


def format_date_range(raw: pd.DataFrame) -> str:
    if raw.empty or "Date" not in raw.columns:
        return "-"
    parsed = parse_moka_dates(raw["Date"])
    parsed = parsed.dropna()
    if parsed.empty:
        return "-"
    start = parsed.min().strftime("%d-%m-%Y")
    end = parsed.max().strftime("%d-%m-%Y")
    return start if start == end else f"{start} s.d. {end}"


def report_date_tag(raw: pd.DataFrame) -> str:
    if raw.empty or "Date" not in raw.columns:
        return datetime.now().strftime("%d-%m-%Y")
    parsed = parse_moka_dates(raw["Date"]).dropna()
    if parsed.empty:
        return datetime.now().strftime("%d-%m-%Y")
    return parsed.max().strftime("%d-%m-%Y")


def read_moka_file(uploaded_file) -> pd.DataFrame:
    """Baca satu CSV Moka, mempertahankan SKU sebagai teks."""
    payload = uploaded_file.getvalue()
    last_error = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            frame = pd.read_csv(
                io.BytesIO(payload),
                dtype=str,
                keep_default_na=False,
                encoding=encoding,
            )
            frame.columns = [str(c).strip() for c in frame.columns]
            missing = [c for c in MOKA_COLUMNS if c not in frame.columns]
            if missing:
                raise ValueError(
                    "Kolom wajib tidak ditemukan: " + ", ".join(missing)
                )
            return frame[MOKA_COLUMNS].copy()
        except UnicodeDecodeError as exc:
            last_error = exc
        except pd.errors.ParserError as exc:
            last_error = exc
            break
    raise ValueError(f"CSV tidak dapat dibaca: {last_error}")


def _row_signature(row: pd.Series) -> tuple[str, ...]:
    return tuple("" if pd.isna(v) else str(v).strip() for v in row.tolist())


def combine_reports(uploaded_files: list) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    """Gabungkan beberapa laporan; hapus overlap antarfile tanpa menghapus
    baris kembar yang memang ada di dalam file sumber yang sama.
    """
    all_frames: list[pd.DataFrame] = []
    source_notes: list[dict[str, Any]] = []
    seen_counts: Counter = Counter()

    for file_no, uploaded in enumerate(uploaded_files, start=1):
        frame = read_moka_file(uploaded)
        signatures = [_row_signature(row) for _, row in frame.iterrows()]
        file_counts = Counter(signatures)
        # Dedup hanya terhadap jumlah baris identik yang sudah ada di file sebelumnya.
        to_drop: Counter = Counter()
        for sig, count in file_counts.items():
            to_drop[sig] = min(count, seen_counts[sig])
        remaining_drop = to_drop.copy()
        keep_mask = []
        for sig in signatures:
            if remaining_drop[sig] > 0:
                keep_mask.append(False)
                remaining_drop[sig] -= 1
            else:
                keep_mask.append(True)
        kept = frame.loc[keep_mask].copy()
        all_frames.append(kept)
        seen_counts.update(file_counts)
        source_notes.append({
            "File": uploaded.name,
            "Baris sumber": len(frame),
            "Baris overlap diabaikan": int((~pd.Series(keep_mask)).sum()),
            "Baris ditambahkan": len(kept),
        })

    if not all_frames:
        return pd.DataFrame(columns=MOKA_COLUMNS), source_notes
    combined = pd.concat(all_frames, ignore_index=True)
    return combined, source_notes


# ============================================================
# PEMBERSIHAN REFUND DAN TIPE TRANSAKSI
# ============================================================


def parse_refund_reference(item_name: str) -> str | None:
    match = re.search(r"Full Refund for:\s*(.*?)\s+-\s+", item_name or "", re.IGNORECASE)
    return match.group(1).strip() if match else None


def clean_transactions(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Hapus refund penuh bersama baris penjualan pasangan. Refund parsial,
    refund tanpa pasangan, dan event type tak dikenal masuk ke Pemeriksaan.
    """
    work = raw.copy().reset_index(drop=True)
    for col in NUMERIC_COLUMNS:
        work[col] = pd.to_numeric(work[col], errors="coerce").fillna(0.0)
    for col in MOKA_COLUMNS:
        if col not in NUMERIC_COLUMNS:
            work[col] = normalize_text(work[col])

    event = work["Event Type"].str.casefold().str.strip()
    payment_indices = set(work.index[event.eq("payment")].tolist())
    refund_indices = work.index[event.eq("refund")].tolist()
    remove_indices: set[int] = set()
    matched_audit: list[dict[str, Any]] = []
    issues: list[dict[str, Any]] = []

    for refund_idx in refund_indices:
        refund = work.loc[refund_idx]
        item_text = str(refund["Items"])
        receipt_ref = parse_refund_reference(item_text)
        sku = str(refund["SKU"]).strip()
        refund_qty = abs(float(refund["Quantity"]))
        refund_value = abs(float(refund["Net Sales"]) + float(refund["Tax"]))

        if re.search(r"Partial Refund for:", item_text, re.IGNORECASE):
            issues.append({
                "Jenis": "Refund parsial perlu cek",
                "Tanggal": refund["Date"],
                "No. Struk": refund["Receipt Number"],
                "SKU": sku,
                "Barang": item_text,
                "Keterangan": "Refund parsial tidak dihapus otomatis. Penjualan asal tetap dihitung sampai diverifikasi.",
            })
            continue

        if not receipt_ref:
            issues.append({
                "Jenis": "Refund tanpa referensi Full Refund",
                "Tanggal": refund["Date"],
                "No. Struk": refund["Receipt Number"],
                "SKU": sku,
                "Barang": item_text,
                "Keterangan": "Tidak menemukan pola 'Full Refund for: <struk> - ...'. Refund tidak dihitung; cek manual.",
            })
            continue

        candidates = work.loc[
            work.index.isin(payment_indices - remove_indices)
            & work["Receipt Number"].astype(str).eq(receipt_ref)
            & work["SKU"].astype(str).str.strip().eq(sku)
        ].copy()

        if candidates.empty:
            issues.append({
                "Jenis": "Refund tanpa pasangan",
                "Tanggal": refund["Date"],
                "No. Struk": receipt_ref,
                "SKU": sku,
                "Barang": item_text,
                "Keterangan": "Penjualan Payment dengan nomor struk dan SKU yang sama tidak ditemukan.",
            })
            continue

        candidates["_nilai_pembayaran"] = candidates["Net Sales"] + candidates["Tax"]
        candidates["_qty_abs"] = candidates["Quantity"].abs()
        exact = candidates[
            (candidates["_nilai_pembayaran"].sub(refund_value).abs() <= 0.02)
            & (candidates["_qty_abs"].sub(refund_qty).abs() <= 0.000001)
        ]

        if len(exact) == 1:
            sale_idx = int(exact.index[0])
            remove_indices.add(refund_idx)
            remove_indices.add(sale_idx)
            sale = work.loc[sale_idx]
            matched_audit.append({
                "Tanggal refund": refund["Date"],
                "No. Struk": receipt_ref,
                "SKU": sku,
                "Nama barang": sale["Items"],
                "Qty penjualan": sale["Quantity"],
                "Qty refund": refund["Quantity"],
                "Nilai penjualan + pajak": float(sale["Net Sales"] + sale["Tax"]),
                "Nilai refund + pajak": -refund_value,
                "Status": "Refund penuh dan penjualan asal dihapus",
            })
        else:
            detail = (
                "Ditemukan beberapa baris penjualan yang cocok; pasangan tidak dipilih otomatis."
                if len(exact) > 1
                else "Struk dan SKU ditemukan, tetapi nilai/qty refund tidak sama dengan penjualan. Kemungkinan refund sebagian atau perlu pemeriksaan."
            )
            issues.append({
                "Jenis": "Refund tidak cocok / kemungkinan sebagian",
                "Tanggal": refund["Date"],
                "No. Struk": receipt_ref,
                "SKU": sku,
                "Barang": item_text,
                "Keterangan": detail,
            })

    # Event type di luar Payment, Refund, Cancel/Void harus diperiksa.
    known = {"payment", "refund"} | CANCEL_EVENT_TYPES
    for idx in work.index[~event.isin(known)]:
        row = work.loc[idx]
        issues.append({
            "Jenis": "Event Type tidak dikenal",
            "Tanggal": row["Date"],
            "No. Struk": row["Receipt Number"],
            "SKU": row["SKU"],
            "Barang": row["Items"],
            "Keterangan": f"Event Type '{row['Event Type']}' tidak dihitung. Mohon verifikasi.",
        })

    # Hanya baris Payment yang valid dihitung. Refund, Cancel/Void dan event lain tidak masuk.
    keep_payment = event.eq("payment") & ~work.index.isin(remove_indices)
    cleaned = work.loc[keep_payment].copy().reset_index(drop=True)
    # Audit pasangan refund menampilkan kedua baris yang dibuang, sedangkan refund tetap tersedia
    # pada Riwayat Kumulatif agar dapat diaudit kembali.
    matched_df = pd.DataFrame(matched_audit)
    issues_df = pd.DataFrame(issues)
    return cleaned, matched_df, issues_df


# ============================================================
# ALOKASI VOUCHER DAN EKSPANSI BUNDLING
# ============================================================

VOUCHER_ERL_100K_LABEL = "voucher erl 100k"
DISKON_CUSTOM_RP_LABEL = "diskon custom rp."
VOUCHER_ROUNDING_UNIT = 100_000


def load_bundling_definitions() -> pd.DataFrame:
    """Load the normalized Bundling sheet from bundling.xlsx."""
    required = [
        "Bundle Name", "SKU", "Items Name", "Category", "Brand",
        "Basic - Price", "Qty per Bundle", "Bundle Price", "Status",
    ]
    if not BUNDLING_FILE.exists():
        return pd.DataFrame(columns=required)

    try:
        frame = pd.read_excel(
            BUNDLING_FILE,
            sheet_name="Bundling",
            dtype={"SKU": str},
            engine="openpyxl",
        )
    except Exception as exc:
        raise ValueError(
            f"File {BUNDLING_FILE.name} tidak dapat dibaca. "
            f"Pastikan ada sheet 'Bundling' dan file .xlsx valid. Detail: {exc}"
        ) from exc

    frame.columns = [str(column).strip() for column in frame.columns]
    missing = [column for column in required if column not in frame.columns]
    if missing:
        raise ValueError(
            "Header bundling tidak sesuai. Kolom yang belum ada: " + ", ".join(missing)
        )

    frame = frame[required].copy()
    for column in ("Bundle Name", "SKU", "Items Name", "Category", "Brand", "Status"):
        frame[column] = normalize_text(frame[column])
    frame["Basic - Price"] = pd.to_numeric(frame["Basic - Price"], errors="coerce").fillna(0.0)
    frame["Qty per Bundle"] = pd.to_numeric(frame["Qty per Bundle"], errors="coerce").fillna(1.0)
    frame["Bundle Price"] = pd.to_numeric(frame["Bundle Price"], errors="coerce").fillna(0.0)
    frame = frame[
        frame["Bundle Name"].ne("")
        & frame["SKU"].ne("")
        & frame["Items Name"].ne("")
        & frame["Status"].str.casefold().eq("active")
    ].copy()
    return frame.reset_index(drop=True)


def _allocate_amount_by_receipt(
    group: pd.DataFrame,
    amount: float,
) -> pd.Series:
    """Allocate a receipt-level voucher to its item rows proportionally.

    The preferred weight is Net Sales + Tax. If all items are fully discounted,
    use Gross Sales + Tax; if that is also zero, use item quantity, then equal shares.
    """
    if amount <= 0 or group.empty:
        return pd.Series(0.0, index=group.index, dtype="float64")

    net_basis = (
        pd.to_numeric(group["Net Sales"], errors="coerce").fillna(0.0)
        + pd.to_numeric(group["Tax"], errors="coerce").fillna(0.0)
    ).clip(lower=0.0)
    if float(net_basis.sum()) > 0:
        weights = net_basis
    else:
        gross_basis = (
            pd.to_numeric(group["Gross Sales"], errors="coerce").fillna(0.0)
            + pd.to_numeric(group["Tax"], errors="coerce").fillna(0.0)
        ).clip(lower=0.0)
        if float(gross_basis.sum()) > 0:
            weights = gross_basis
        else:
            qty_basis = pd.to_numeric(group["Quantity"], errors="coerce").fillna(0.0).abs()
            weights = qty_basis if float(qty_basis.sum()) > 0 else pd.Series(1.0, index=group.index)

    total_weight = float(weights.sum())
    if total_weight <= 0:
        return pd.Series(0.0, index=group.index, dtype="float64")
    return (weights / total_weight) * float(amount)


def allocate_receipt_vouchers(data: pd.DataFrame) -> pd.DataFrame:
    """Add eligible receipt-level voucher/discount values back to item rows.

    Moka can combine discount names in one cell, e.g.
    "Voucher ERL 100K, DISKON CUSTOM Rp.". Therefore use contains(), not
    exact equality. When both apply, the receipt's Discounts total includes
    both amounts: subtract the single Rp100,000 ERL voucher first, then
    round only the remaining DISKON CUSTOM Rp. amount to the nearest Rp100,000.
    """
    result = data.copy()
    result["Voucher_ERL_100K_Allocated"] = 0.0
    result["Diskon_Custom_Rp_Allocated"] = 0.0
    result["Voucher_Allocated"] = 0.0

    result["_discount_label_norm"] = normalize_text(
        result["Discount Applied"]
    ).str.casefold()

    # Date is part of the key as a safeguard against a receipt identifier reused
    # on another date. Empty receipt numbers are kept as separate row groups.
    result["_voucher_receipt_key"] = result["Receipt Number"].astype(str).str.strip()
    blank_receipt = result["_voucher_receipt_key"].eq("")
    result.loc[blank_receipt, "_voucher_receipt_key"] = [
        f"__blank_receipt_row_{index}" for index in result.index[blank_receipt]
    ]

    group_columns = ["Date", "_voucher_receipt_key"]
    for _, group in result.groupby(group_columns, sort=False, dropna=False):
        labels = group["_discount_label_norm"]
        has_erl_voucher = labels.str.contains(
            re.escape(VOUCHER_ERL_100K_LABEL), regex=True, na=False
        ).any()
        has_custom_rp = labels.str.contains(
            re.escape(DISKON_CUSTOM_RP_LABEL), regex=True, na=False
        ).any()

        # Total discount and remaining customer payment at receipt level.
        # A fully covered voucher receipt can have a real consumption value
        # below Rp100,000 (e.g. gross Rp94,000, discount Rp94,000, net Rp0).
        receipt_discount_total = float(
            pd.to_numeric(group["Discounts"], errors="coerce")
            .fillna(0.0)
            .sum()
        )
        receipt_net_total = float(
            (
                pd.to_numeric(group["Net Sales"], errors="coerce").fillna(0.0)
                + pd.to_numeric(group["Tax"], errors="coerce").fillna(0.0)
            ).sum()
        )
        fully_voucher_covered = (
            abs(receipt_net_total) <= 0.01 and receipt_discount_total > 0
        )

        # Voucher ERL is still one nominal Rp100,000 voucher per receipt.
        # When the receipt is fully covered and the actual discounts are below
        # Rp100,000, add back only the amount actually consumed, not Rp100,000.
        if has_erl_voucher:
            erl_amount = (
                min(100_000.0, max(0.0, receipt_discount_total))
                if fully_voucher_covered else 100_000.0
            )
        else:
            erl_amount = 0.0

        # DISKON CUSTOM Rp. is calculated from the receipt-level Discounts total,
        # after removing the ERL component if both labels appear together.
        if has_custom_rp:
            custom_discount = max(0.0, receipt_discount_total - erl_amount)
            if fully_voucher_covered:
                # Special rule: for a fully voucher-covered receipt (Net Sales + Tax = 0),
                # use the actual discount amount as omzet. Do NOT round to Rp100,000.
                custom_amount = custom_discount
            else:
                # For ordinary non-zero receipts retain the Rp100,000 rounding rule.
                custom_amount = (
                    math.floor(custom_discount / VOUCHER_ROUNDING_UNIT + 0.5)
                    * VOUCHER_ROUNDING_UNIT
                )
        else:
            custom_amount = 0.0

        # For fully covered receipts where the ERL label is present without a
        # separate custom-Rp label, erl_amount above is also the actual value used.

        if erl_amount:
            result.loc[group.index, "Voucher_ERL_100K_Allocated"] = (
                _allocate_amount_by_receipt(group, erl_amount).values
            )
        if custom_amount:
            result.loc[group.index, "Diskon_Custom_Rp_Allocated"] = (
                _allocate_amount_by_receipt(group, custom_amount).values
            )

    result["Voucher_Allocated"] = (
        result["Voucher_ERL_100K_Allocated"]
        + result["Diskon_Custom_Rp_Allocated"]
    )
    result.drop(columns=["_discount_label_norm", "_voucher_receipt_key"], inplace=True)
    return result


def _normalise_bundle_key(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip()).casefold()


def expand_bundle_sales(
    data: pd.DataFrame,
    bundling_definitions: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, int]:
    """Replace each sold bundle row with its component SKU rows.

    Financial values (including allocated vouchers) are split by component
    Basic - Price x Qty per Bundle. The original package's total amount is
    preserved; quantity becomes the component quantity sold.
    """
    required_money = [
        "Gross Sales", "Discounts", "Refunds", "Net Sales", "Gratuity", "Tax",
        "Voucher_ERL_100K_Allocated", "Diskon_Custom_Rp_Allocated", "Voucher_Allocated",
    ]
    bundle_map: dict[str, pd.DataFrame] = {}
    if not bundling_definitions.empty:
        for bundle_name, components in bundling_definitions.groupby("Bundle Name", sort=False):
            bundle_map[_normalise_bundle_key(bundle_name)] = components.copy()

    expanded_rows: list[dict[str, Any]] = []
    unresolved: list[dict[str, Any]] = []
    expanded_count = 0

    for _, source_row in data.iterrows():
        row = source_row.to_dict()
        item_name = str(row.get("Items", "")).strip()
        brand_name = str(row.get("Brand", "")).strip().casefold()
        key = _normalise_bundle_key(item_name)
        is_bundle = key in bundle_map or brand_name in {"bundle_package", "bundle package"}

        if not is_bundle:
            row.setdefault("Nama Paket Asal", "")
            expanded_rows.append(row)
            continue

        components = bundle_map.get(key)
        if components is None or components.empty:
            row["Nama Paket Asal"] = item_name
            expanded_rows.append(row)
            unresolved.append({
                "Jenis": "Paket bundling belum terdaftar",
                "Tanggal": row.get("Date", ""),
                "No. Struk": row.get("Receipt Number", ""),
                "SKU": row.get("SKU", ""),
                "Barang": item_name,
                "Keterangan": (
                    "Nama paket tidak ditemukan pada sheet Bundling di bundling.xlsx. "
                    "Paket tetap dipertahankan sebagai baris Bundle_Package dan perlu diperbarui."
                ),
            })
            continue

        component_weights = (
            pd.to_numeric(components["Basic - Price"], errors="coerce").fillna(0.0).clip(lower=0.0)
            * pd.to_numeric(components["Qty per Bundle"], errors="coerce").fillna(1.0).clip(lower=0.0)
        )
        if float(component_weights.sum()) <= 0:
            component_weights = (
                pd.to_numeric(components["Qty per Bundle"], errors="coerce")
                .fillna(1.0).clip(lower=0.0)
            )
        if float(component_weights.sum()) <= 0:
            component_weights = pd.Series(1.0, index=components.index)
        weights = component_weights / float(component_weights.sum())

        original_qty = float(pd.to_numeric(pd.Series([row.get("Quantity", 0)]), errors="coerce").fillna(0.0).iloc[0])
        for comp_index, (_, component) in enumerate(components.iterrows()):
            weight = float(weights.loc[component.name])
            component_row = dict(row)
            component_row["Nama Paket Asal"] = item_name
            component_row["Items"] = str(component["Items Name"])
            component_row["SKU"] = str(component["SKU"])
            component_row["Category"] = str(component["Category"])
            component_row["Brand"] = str(component["Brand"])
            component_row["Quantity"] = (
                original_qty * float(component["Qty per Bundle"])
            )
            for column in required_money:
                value = float(
                    pd.to_numeric(
                        pd.Series([row.get(column, 0.0)]), errors="coerce"
                    ).fillna(0.0).iloc[0]
                )
                component_row[column] = value * weight
            expanded_rows.append(component_row)
        expanded_count += 1

    result = pd.DataFrame(expanded_rows)
    issues = pd.DataFrame(
        unresolved,
        columns=["Jenis", "Tanggal", "No. Struk", "SKU", "Barang", "Keterangan"],
    )
    return result.reset_index(drop=True), issues, expanded_count



# ============================================================
# KLASIFIKASI PRODUK DAN PENGELOMPOKAN SKU
# ============================================================


def classify_products(cleaned: pd.DataFrame) -> pd.DataFrame:
    df = cleaned.copy()
    for col in ("Category", "Brand", "Items", "SKU"):
        df[col] = normalize_text(df[col])

    category_u = df["Category"].str.upper()
    brand_u = df["Brand"].str.upper()
    item_u = df["Items"].str.upper()
    custom = item_u.str.strip().eq("CUSTOM AMOUNT")
    stationery = (
        brand_u.str.contains("SUMA ALPHA INDONESIA", na=False)
        | category_u.str.contains(r"STATIONARY|STATIONERY", regex=True, na=False)
        | item_u.str.startswith(("ATK-", "AM-", "BTK-", "BTB-"), na=False)
    )
    merchandise = category_u.str.contains("1702 MERCHANDISE", na=False)
    learning_tools = (
        item_u.str.contains(r"KARTU BELAJAR|\bAPE\b", regex=True, na=False)
        | category_u.str.contains(r"\bAPE\b", regex=True, na=False)
    )
    book = category_u.str.contains("BUKU", na=False) | learning_tools
    known_book_brand = brand_u.eq("ERLANGGA MAHAMERU") & ~custom

    product_type = pd.Series("Perlu Cek", index=df.index, dtype="object")
    product_type.loc[book | known_book_brand] = "Buku"
    product_type.loc[merchandise] = "Merchandise"
    product_type.loc[stationery] = "ATK"
    product_type.loc[custom] = "Custom Amount"
    df["Tipe Produk"] = product_type

    # Merchandise kategori 1702 dilaporkan dengan brand THYNKLAB.
    df["Brand Laporan"] = df["Brand"].replace({"": "Tidak Diketahui"})
    df.loc[merchandise, "Brand Laporan"] = "THYNKLAB"
    df.loc[custom, "Brand Laporan"] = "Custom Amount"

    # Aturan nama produk berdasarkan SKU.
    sku_is_311 = df["SKU"].str.startswith("311-", na=False)
    df["Nama Produk"] = df["Items"].astype(str).str.strip()
    df.loc[~sku_is_311 & df["SKU"].ne(""), "Nama Produk"] = (
        "TB | " + df.loc[~sku_is_311 & df["SKU"].ne(""), "Items"].astype(str).str.strip()
    )

    # Tandai produk/brand yang tidak dikenali, tetapi jangan membuangnya dari kedua file.
    # Unbranded pada Custom Amount dikecualikan; produk lain dengan brand kosong/
    # Unbranded tetap dimasukkan ke daftar pemeriksaan.
    brand_check = ~brand_u.isin(KNOWN_BRANDS) & ~custom & ~merchandise
    category_unknown = category_u.eq("") | category_u.eq("UNCATEGORIZED")
    missing_sku = df["SKU"].eq("") & ~custom
    df["Perlu Dicek"] = brand_check | (category_unknown & ~custom) | missing_sku | product_type.eq("Perlu Cek")
    df["Alasan Cek"] = ""
    df.loc[brand_check, "Alasan Cek"] = "Brand baru/tidak dikenal"
    df.loc[category_unknown & ~custom, "Alasan Cek"] = "Kategori kosong/Uncategorized"
    df.loc[missing_sku, "Alasan Cek"] = "SKU kosong"
    df.loc[product_type.eq("Perlu Cek"), "Alasan Cek"] = "Kategori/jenis produk perlu verifikasi"
    return df


def aggregate_sku(data: pd.DataFrame) -> pd.DataFrame:
    """Agregasi SKU; Total Rupiah adalah omzet nett (Net Sales + Tax)."""
    columns = ["SKU", "Nama Produk", "Kategori", "Tipe Produk", "Qty", "Total Rupiah"]
    eligible = data[
        data["SKU"].astype(str).str.strip().ne("")
        & ~data["Items"].astype(str).str.strip().str.casefold().eq("custom amount")
    ].copy()
    if eligible.empty:
        return pd.DataFrame(columns=columns)

    rows = []
    for sku, group in eligible.groupby("SKU", sort=False, dropna=False):
        names = group["Nama Produk"].replace("", pd.NA).dropna()
        categories = group["Category"].replace("", pd.NA).dropna()
        product_types = group["Tipe Produk"].replace("", pd.NA).dropna()
        name = names.mode().iloc[0] if not names.empty else "(Nama tidak tersedia)"
        category = categories.mode().iloc[0] if not categories.empty else "-"
        product_type = product_types.mode().iloc[0] if not product_types.empty else "Perlu Cek"
        qty = float(group["Quantity"].sum())
        nett_omzet = float((group["Net Sales"] + group["Tax"]).sum())
        rows.append({
            "SKU": str(sku),
            "Nama Produk": name,
            "Kategori": category,
            "Tipe Produk": product_type,
            "Qty": qty,
            "Total Rupiah": nett_omzet,
        })
    return pd.DataFrame(rows, columns=columns)


def rank_top20(aggregated: pd.DataFrame, metric: str) -> tuple[pd.DataFrame, dict[str, Any]]:
    if aggregated.empty:
        empty = aggregated.copy()
        empty.insert(0, "Top", pd.Series(dtype="int64"))
        return empty, {"boundary_value": None, "excluded_tied": 0, "tied_total": 0}
    if metric == "Qty":
        ordered = aggregated.sort_values(
            ["Qty", "Total Rupiah", "Nama Produk"],
            ascending=[False, False, True],
            kind="mergesort",
        )
    else:
        ordered = aggregated.sort_values(
            ["Total Rupiah", "Qty", "Nama Produk"],
            ascending=[False, False, True],
            kind="mergesort",
        )
    top = ordered.head(20).copy().reset_index(drop=True)
    tie = {"boundary_value": None, "excluded_tied": 0, "tied_total": 0}
    if len(ordered) >= 20:
        boundary_value = float(top.iloc[19][metric])
        at_boundary = ordered[ordered[metric].sub(boundary_value).abs() < 0.000001]
        included_skus = set(top["SKU"].astype(str))
        excluded = at_boundary[~at_boundary["SKU"].astype(str).isin(included_skus)]
        tie = {
            "boundary_value": boundary_value,
            "excluded_tied": int(len(excluded)),
            "tied_total": int(len(at_boundary)),
        }
    top.insert(0, "Top", range(1, len(top) + 1))
    return top, tie


def _load_image_font(size: int, bold: bool = False):
    """Load a readable system font, with a portable Pillow fallback."""
    candidates = (
        [
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
        ] if bold else [
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
        ]
    )
    for candidate in candidates:
        try:
            return ImageFont.truetype(candidate, size=size)
        except OSError:
            pass
    # Pillow 10.1+ menyediakan font bawaan scalable berbasis TrueType.
    # Gunakan ukuran yang diminta agar JPEG tidak memakai bitmap 10px
    # ketika font sistem tidak tersedia di Streamlit Cloud.
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        # Kompatibilitas untuk Pillow lama yang belum mendukung parameter size.
        try:
            return ImageFont.truetype("DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf", size=size)
        except OSError:
            return ImageFont.load_default()


def _wrap_image_text(draw, value: Any, font, max_width: int) -> list[str]:
    """Wrap a cell's text to fit the image column width."""
    text_value = "" if value is None or pd.isna(value) else str(value).strip()
    if not text_value:
        return [""]
    words = text_value.split()
    lines: list[str] = []
    current = ""
    for word in words:
        candidate = word if not current else f"{current} {word}"
        if draw.textlength(candidate, font=font) <= max_width:
            current = candidate
            continue
        if current:
            lines.append(current)
            current = ""
        # Split an unusually long unbroken token rather than clipping it.
        if draw.textlength(word, font=font) <= max_width:
            current = word
        else:
            fragment = ""
            for char in word:
                candidate_fragment = fragment + char
                if fragment and draw.textlength(candidate_fragment, font=font) > max_width:
                    lines.append(fragment)
                    fragment = char
                else:
                    fragment = candidate_fragment
            current = fragment
    if current:
        lines.append(current)
    return lines or [""]


def format_qty_display(value: Any) -> str:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value or "0")
    return f"{number:,.2f}".rstrip("0").rstrip(".").replace(",", "X").replace(".", ",").replace("X", ".")


def format_rupiah_display(value: Any) -> str:
    try:
        number = float(value)
    except (TypeError, ValueError):
        number = 0.0
    return "Rp " + f"{number:,.0f}".replace(",", ".")


def build_best_seller_jpeg(
    top: pd.DataFrame,
    section_title: str,
    event_title: str,
    period_label: str,
    scope_name: str,
    ranking_label: str,
) -> bytes:
    """Render tabel Best Seller sebagai JPEG landscape siap dikirim."""
    columns = ["Top", "SKU", "Nama Produk", "Kategori", "Tipe Produk", "Qty", "Total Rupiah"]
    view = top.copy()
    if "No" in view.columns and "Top" not in view.columns:
        view = view.rename(columns={"No": "Top"})
    for column in columns:
        if column not in view.columns:
            view[column] = pd.Series(dtype="object")
    view = view[columns].copy()

    # Mendekati format workbook contoh: judul terpusat, header biru muda,
    # tujuh kolom inti, garis tabel hitam, dan tanpa kolom tambahan.
    widths = [82, 255, 760, 620, 235, 130, 285]
    margin = 48
    width = sum(widths) + margin * 2
    title_font = _load_image_font(38, bold=True)
    subtitle_font = _load_image_font(25, bold=True)
    detail_font = _load_image_font(21, bold=False)
    header_font = _load_image_font(22, bold=True)
    body_font = _load_image_font(20, bold=False)
    footer_font = _load_image_font(17, bold=False)

    probe = Image.new("RGB", (width, 100), "white")
    probe_draw = ImageDraw.Draw(probe)
    header_h = 66
    prepared_rows = []
    row_heights = []
    for _, row in view.iterrows():
        cells = [
            str(row["Top"]),
            str(row["SKU"]),
            str(row["Nama Produk"]),
            str(row["Kategori"]),
            str(row["Tipe Produk"]),
            format_qty_display(row["Qty"]),
            format_rupiah_display(row["Total Rupiah"]),
        ]
        wrapped = []
        for i, value in enumerate(cells):
            if i in (2, 3):
                wrapped.append(_wrap_image_text(probe_draw, value, body_font, widths[i] - 28))
            else:
                wrapped.append([value])
        prepared_rows.append(wrapped)
        max_lines = max(len(lines) for lines in wrapped)
        row_heights.append(max(58, max_lines * 29 + 24))

    title_h = 72
    subtitle_h = 46
    detail_h = 38
    gap_h = 18
    footer_h = 54
    table_h = header_h + sum(row_heights)
    height = margin + title_h + subtitle_h + detail_h + gap_h + table_h + footer_h + margin
    image = Image.new("RGB", (width, height), "#FFFFFF")
    draw = ImageDraw.Draw(image)

    def centered(text_value: str, y: int, font, fill: str):
        box = draw.textbbox((0, 0), text_value, font=font)
        text_width = box[2] - box[0]
        draw.text(((width - text_width) / 2, y), text_value, font=font, fill=fill)

    y = margin
    centered(section_title, y, title_font, "#172B4D")
    y += title_h
    centered(event_title, y, subtitle_font, "#243B53")
    y += subtitle_h
    centered(f"{scope_name}  |  Periode {period_label}  |  {ranking_label}", y, detail_font, "#344054")
    y += detail_h + gap_h

    headers = columns
    x_positions = [margin]
    for col_width in widths:
        x_positions.append(x_positions[-1] + col_width)
    # Header row.
    for idx, header in enumerate(headers):
        x0, x1 = x_positions[idx], x_positions[idx + 1]
        draw.rectangle((x0, y, x1, y + header_h), fill="#B4C7E7", outline="#1F2937", width=2)
        bbox = draw.textbbox((0, 0), header, font=header_font)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        draw.text((x0 + (widths[idx] - tw) / 2, y + (header_h - th) / 2 - 2), header,
                  font=header_font, fill="#111827")
    y += header_h

    for row_idx, wrapped in enumerate(prepared_rows):
        row_h = row_heights[row_idx]
        fill = "#FFFFFF" if row_idx % 2 == 0 else "#F7F9FC"
        for idx, lines in enumerate(wrapped):
            x0, x1 = x_positions[idx], x_positions[idx + 1]
            draw.rectangle((x0, y, x1, y + row_h), fill=fill, outline="#344054", width=1)
            line_height = 29
            block_height = len(lines) * line_height
            text_y = y + (row_h - block_height) / 2
            align = "left" if idx in (1, 2, 3) else ("right" if idx in (5, 6) else "center")
            for line in lines:
                bbox = draw.textbbox((0, 0), line, font=body_font)
                tw = bbox[2] - bbox[0]
                if align == "left":
                    tx = x0 + 12
                elif align == "right":
                    tx = x1 - tw - 12
                else:
                    tx = x0 + (widths[idx] - tw) / 2
                draw.text((tx, text_y), line, font=body_font, fill="#101828")
                text_y += line_height
        y += row_h

    footer = "Total Rupiah = Net Sales + Tax (omzet nett setelah diskon)"
    footer_y = y + 17
    draw.text((margin, footer_y), footer, font=footer_font, fill="#475467")

    output = io.BytesIO()
    image.save(output, format="JPEG", quality=94, optimize=True, dpi=(180, 180))
    output.seek(0)
    return output.getvalue()


# ============================================================
# RINGKASAN
# ============================================================


def summarize_scope(data: pd.DataFrame) -> dict[str, Any]:
    summary: dict[str, Any] = {}
    for product_type in ["Buku", "Merchandise", "ATK", "Custom Amount", "Perlu Cek"]:
        subset = data[data["Tipe Produk"].eq(product_type)]
        voucher_erl = float(subset.get(
            "Voucher_ERL_100K_Allocated", pd.Series(0.0, index=subset.index)
        ).sum())
        custom_voucher = float(subset.get(
            "Diskon_Custom_Rp_Allocated", pd.Series(0.0, index=subset.index)
        ).sum())
        summary[product_type] = {
            "rows": int(len(subset)),
            "qty": float(subset["Quantity"].sum()),
            "gross": float((subset["Gross Sales"] + subset["Tax"]).sum()),
            "voucher_erl_100k": voucher_erl,
            "diskon_custom_rp": custom_voucher,
            "voucher": voucher_erl + custom_voucher,
            "after": float((subset["Net Sales"] + subset["Tax"]).sum()) + voucher_erl + custom_voucher,
        }
    total_voucher_erl = float(data.get(
        "Voucher_ERL_100K_Allocated", pd.Series(0.0, index=data.index)
    ).sum())
    total_custom_voucher = float(data.get(
        "Diskon_Custom_Rp_Allocated", pd.Series(0.0, index=data.index)
    ).sum())
    summary["Total"] = {
        "rows": int(len(data)),
        "qty": float(data["Quantity"].sum()),
        "gross": float((data["Gross Sales"] + data["Tax"]).sum()),
        "voucher_erl_100k": total_voucher_erl,
        "diskon_custom_rp": total_custom_voucher,
        "voucher": total_voucher_erl + total_custom_voucher,
        "after": float((data["Net Sales"] + data["Tax"]).sum()) + total_voucher_erl + total_custom_voucher,
        "transactions": int(data["Receipt Number"].nunique()),
    }
    return summary


def build_wa_text(
    daily_summary: dict[str, Any],
    cumulative_summary: dict[str, Any],
    daily_number: int,
    total_days: int,
    daily_date,
    first_date,
    last_date,
    event_title: str,
    event_location: str,
    daily_transactions: int,
    cumulative_transactions: int,
) -> str:
    """Buat format laporan WhatsApp harian dan kumulatif IBF."""

    def append_sales_block(
        lines: list[str],
        summary: dict[str, Any],
        heading: str,
        transaction_count: int,
    ):
        # Custom Amount digabung ke Buku Erlangga agar sesuai format rekap IBF.
        book_total = summary['Buku']['after'] + summary['Custom Amount']['after']
        lines.extend([
            heading,
            f"• Buku Erlangga : {rupiah_wa(book_total)}",
            f"• Thynklab : {rupiah_wa(summary['Merchandise']['after'])}",
            f"• Suma : {rupiah_wa(summary['ATK']['after'])}",
        ])
        voucher_erl = float(summary["Total"].get("voucher_erl_100k", 0.0))
        custom_voucher = float(summary["Total"].get("diskon_custom_rp", 0.0))
        if voucher_erl or custom_voucher:
            lines.extend([
                f"• Alokasi Voucher ERL 100K : {rupiah_wa(voucher_erl)}",
                f"• Alokasi DISKON CUSTOM Rp. : {rupiah_wa(custom_voucher)}",
                "(Alokasi voucher sudah termasuk dalam omzet brand dan total penjualan di atas.)",
            ])

        # Jika masih ada nominal produk yang belum terklasifikasi, tampilkan agar
        # rincian kategori tetap bisa direkonsiliasi dengan total penjualan.
        listed_total = (
            book_total
            + summary['Merchandise']['after']
            + summary['ATK']['after']
        )
        other_total = summary['Total']['after'] - listed_total
        if abs(other_total) >= 0.5:
            lines.append(
                f"• Lainnya (Custom Amount/produk perlu verifikasi) : {rupiah_wa(other_total)}"
            )

        lines.extend([
            "",
            f"Total Transaksi : {transaction_count} transaksi",
            f"Total Penjualan : *{rupiah_wa(summary['Total']['after'])}*",
        ])

    daily_label = f"{daily_number}"
    if total_days == 1:
        cumulative_heading = (
            f"2. Total Penjualan Hari ke-1 ({format_date_span(first_date, last_date)})"
        )
    else:
        cumulative_heading = (
            f"2. Total Penjualan Hari ke 1-{total_days} "
            f"({format_date_span(first_date, last_date)})"
        )

    lines = [
        "Bapak Willyanoes ysh,",
        "Bapak Adriansyah ysh,",
        "Bapak Rendra Y. W ysh,",
        "Bapak Wahyu Agung S ysh,",
        "Bapak Sigit Purnomo ysh,",
        "",
        f"Izin melaporkan hasil penjualan {event_title} yang berlokasi di {event_location} sebagai berikut :",
        "",
    ]

    append_sales_block(
        lines,
        daily_summary,
        f"1. Hasil Penjualan Hari ke-{daily_label} ({format_date_id(daily_date)})",
        daily_transactions,
    )
    lines.append("")
    append_sales_block(
        lines, cumulative_summary, cumulative_heading, cumulative_transactions
    )
    lines.extend([
        "",
        "Demikian laporan yang dapat kami sampaikan. Atas perhatian kami haturkan terima kasih.",
        "Salam Solid Victory",
    ])
    return "\n".join(lines)


# ============================================================
# EXCEL OUTPUT
# ============================================================


def _write_dataframe_with_style(writer, frame: pd.DataFrame, sheet_name: str, money_cols=None):
    frame.to_excel(writer, sheet_name=sheet_name, index=False)
    workbook = writer.book
    ws = writer.sheets[sheet_name]
    header_fmt = workbook.add_format({
        "bold": True, "font_color": "white", "bg_color": "#243B53",
        "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True,
    })
    for col_num, col_name in enumerate(frame.columns):
        ws.write(0, col_num, col_name, header_fmt)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(len(frame), 1), max(len(frame.columns) - 1, 0))
    ws.set_row(0, 30)
    for col_num, col_name in enumerate(frame.columns):
        if col_name in (money_cols or []):
            ws.set_column(col_num, col_num, 19, workbook.add_format({"num_format": '"Rp" #,##0.00;[Red]("Rp" #,##0.00)'}))
        elif col_name in ("Nama Produk", "Items", "Barang", "Keterangan", "Category", "Kategori"):
            ws.set_column(col_num, col_num, 34)
        elif col_name in ("SKU", "Receipt Number", "No. Struk"):
            ws.set_column(col_num, col_num, 20)
        else:
            ws.set_column(col_num, col_num, 15)
    return ws


def _excel_escape(value: str) -> str:
    return str(value).replace('"', '""')


def build_excel(
    data: pd.DataFrame,
    top_qty: pd.DataFrame,
    top_rupiah: pd.DataFrame,
    summary: dict[str, Any],
    period: str,
    outlet: str,
    event_title: str,
    event_location: str,
    wa_text: str,
    matched_refunds: pd.DataFrame,
    issues: pd.DataFrame,
    custom_rows_count: int,
    top_qty_tie: dict[str, Any],
    top_rupiah_tie: dict[str, Any],
) -> bytes:
    output = io.BytesIO()
    export_data = data.copy()
    export_data["Total Rupiah"] = export_data["Gross Sales"] + export_data["Tax"]
    export_data["Setelah Diskon"] = export_data["Net Sales"] + export_data["Tax"]
    export_data["Voucher ERL 100K"] = export_data.get(
        "Voucher_ERL_100K_Allocated", pd.Series(0.0, index=export_data.index)
    )
    export_data["DISKON CUSTOM Rp."] = export_data.get(
        "Diskon_Custom_Rp_Allocated", pd.Series(0.0, index=export_data.index)
    )
    export_data["Total Voucher Dialokasikan"] = (
        export_data["Voucher ERL 100K"] + export_data["DISKON CUSTOM Rp."]
    )
    export_data["Omzet Brand"] = (
        export_data["Setelah Diskon"] + export_data["Total Voucher Dialokasikan"]
    )

    # Data transaksi pada Excel adalah Payment yang sudah dibersihkan.
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book
        money_fmt = workbook.add_format({"num_format": '"Rp" #,##0.00;[Red]("Rp" #,##0.00)'})
        total_fmt = workbook.add_format({"bold": True, "top": 1, "num_format": '"Rp" #,##0.00;[Red]("Rp" #,##0.00)'})
        qty_fmt = workbook.add_format({"num_format": "#,##0"})
        cell_center_fmt = workbook.add_format({"valign": "vcenter"})
        title_fmt = workbook.add_format({"bold": True, "font_size": 14, "font_color": "#243B53"})
        label_fmt = workbook.add_format({"bold": True, "bg_color": "#EAF0F6"})
        note_fmt = workbook.add_format({"italic": True, "font_color": "#52606D", "text_wrap": True})

        # ---------------- Data ----------------
        data_sheet = _write_dataframe_with_style(
            writer, export_data, "Data", [
                "Gross Sales", "Discounts", "Refunds", "Net Sales", "Gratuity", "Tax",
                "Total Rupiah", "Setelah Diskon", "Voucher ERL 100K",
                "DISKON CUSTOM Rp.", "Total Voucher Dialokasikan", "Omzet Brand",
            ]
        )
        n_data = len(export_data)
        data_last = max(n_data + 1, 2)
        col_idx = {name: idx for idx, name in enumerate(export_data.columns)}
        total_col = col_idx["Total Rupiah"]
        after_col = col_idx["Setelah Diskon"]
        gross_col = col_idx["Gross Sales"]
        net_col = col_idx["Net Sales"]
        tax_col = col_idx["Tax"]
        voucher_erl_col = col_idx["Voucher ERL 100K"]
        custom_voucher_col = col_idx["DISKON CUSTOM Rp."]
        total_voucher_col = col_idx["Total Voucher Dialokasikan"]
        brand_omzet_col = col_idx["Omzet Brand"]
        for r in range(1, n_data + 1):
            excel_r = r + 1
            data_sheet.write_formula(r, total_col,
                f"={_excel_col(gross_col)}{excel_r}+{_excel_col(tax_col)}{excel_r}",
                money_fmt, float(export_data.iloc[r - 1]["Total Rupiah"]))
            data_sheet.write_formula(r, after_col,
                f"={_excel_col(net_col)}{excel_r}+{_excel_col(tax_col)}{excel_r}",
                money_fmt, float(export_data.iloc[r - 1]["Setelah Diskon"]))
            data_sheet.write_formula(r, total_voucher_col,
                f"={_excel_col(voucher_erl_col)}{excel_r}+{_excel_col(custom_voucher_col)}{excel_r}",
                money_fmt, float(export_data.iloc[r - 1]["Total Voucher Dialokasikan"]))
            data_sheet.write_formula(r, brand_omzet_col,
                f"={_excel_col(after_col)}{excel_r}+{_excel_col(total_voucher_col)}{excel_r}",
                money_fmt, float(export_data.iloc[r - 1]["Omzet Brand"]))
        data_sheet.set_column(0, len(export_data.columns) - 1, 16)
        for col_name in ("Items", "Category", "Brand", "Nama Produk", "Alasan Cek"):
            if col_name in col_idx:
                data_sheet.set_column(col_idx[col_name], col_idx[col_name], 34)
        if "SKU" in col_idx:
            data_sheet.set_column(col_idx["SKU"], col_idx["SKU"], 19)

        # ---------------- Top sheets ----------------
        def write_top_sheet(sheet_name: str, top: pd.DataFrame, metric: str):
            # Format mengikuti contoh Excel: Top, SKU, Nama Produk, Kategori,
            # Tipe Produk, Qty, Total Rupiah (nett omzet setelah diskon).
            headers = ["Top", "SKU", "Nama Produk", "Kategori", "Tipe Produk", "Qty", "Total Rupiah"]
            ws = workbook.add_worksheet(sheet_name)
            writer.sheets[sheet_name] = ws
            ws.merge_range(0, 0, 0, 6, f"Rekap Penjualan {event_title}",
                           workbook.add_format({"bold": True, "font_size": 16, "align": "center", "valign": "vcenter"}))
            ws.merge_range(1, 0, 1, 6, f"Periode {period}",
                           workbook.add_format({"bold": True, "font_size": 12, "align": "center", "valign": "vcenter"}))
            header_fmt = workbook.add_format({
                "bold": True, "font_color": "#111111", "bg_color": "#B4C7E7",
                "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True,
            })
            cell_fmt = workbook.add_format({"border": 1, "valign": "vcenter"})
            center_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter"})
            qty_cell_fmt = workbook.add_format({"border": 1, "align": "right", "num_format": "#,##0"})
            money_cell_fmt = workbook.add_format({"border": 1, "align": "right", "num_format": '"Rp" #,##0;[Red]("Rp" #,##0)'})
            header_row = 3
            for c, header in enumerate(headers):
                ws.write(header_row, c, header, header_fmt)

            sku_data_col = _excel_col(col_idx["SKU"])
            qty_data_col = _excel_col(col_idx["Quantity"])
            nett_data_col = _excel_col(after_col)
            for r, (_, item) in enumerate(top.iterrows(), start=header_row + 1):
                excel_r = r + 1
                ws.write_number(r, 0, int(item["Top"]), center_fmt)
                ws.write_string(r, 1, str(item["SKU"]), cell_fmt)
                ws.write_string(r, 2, str(item["Nama Produk"]), cell_fmt)
                ws.write_string(r, 3, str(item["Kategori"]), cell_fmt)
                ws.write_string(r, 4, str(item["Tipe Produk"]), center_fmt)
                ws.write_formula(r, 5,
                    f"=SUMIF(Data!${sku_data_col}$2:${sku_data_col}${data_last},B{excel_r},Data!${qty_data_col}$2:${qty_data_col}${data_last})",
                    qty_cell_fmt, float(item["Qty"]))
                ws.write_formula(r, 6,
                    f"=SUMIF(Data!${sku_data_col}$2:${sku_data_col}${data_last},B{excel_r},Data!${nett_data_col}$2:${nett_data_col}${data_last})",
                    money_cell_fmt, float(item["Total Rupiah"]))
                ws.set_row(r, 32)

            note_row = header_row + len(top) + 2
            if metric == "Qty":
                tie = top_qty_tie
                title = "TOP 20 PRODUK BERDASARKAN QTY"
            else:
                tie = top_rupiah_tie
                title = "TOP 20 PRODUK BERDASARKAN TOTAL RUPIAH (NETT OMZET)"
            ws.merge_range(note_row, 0, note_row, 6, title, title_fmt)
            if tie.get("excluded_tied", 0) > 0:
                tie_text = f"Seri pada batas peringkat 20: nilai {tie['boundary_value']:,.2f}; {tie['excluded_tied']} produk lain tidak masuk daftar 20 besar."
            else:
                tie_text = "Tidak ada produk lain yang seri pada nilai batas peringkat 20."
            ws.merge_range(note_row + 1, 0, note_row + 1, 6, tie_text, note_fmt)
            ws.freeze_panes(header_row + 1, 0)
            ws.set_row(0, 30)
            ws.set_row(1, 25)
            ws.set_row(header_row, 30)
            ws.set_column("A:A", 8)
            ws.set_column("B:B", 20)
            ws.set_column("C:C", 62)
            ws.set_column("D:D", 58)
            ws.set_column("E:E", 18)
            ws.set_column("F:F", 12)
            ws.set_column("G:G", 22)
            if len(top):
                ws.autofilter(header_row, 0, header_row + len(top), 6)

        write_top_sheet("Top 20 Qty", top_qty, "Qty")
        write_top_sheet("Top 20 Rupiah", top_rupiah, "Total Rupiah")

        # ---------------- Total per Brand (termasuk voucher yang dialokasikan) ----------------
        brand_summary = (
            export_data.groupby("Brand Laporan", dropna=False)
            .agg(Qty=("Quantity", "sum"), **{"Jumlah Baris": ("SKU", "size")})
            .reset_index()
        )
        brand_money = export_data.assign(
            _gross=export_data["Total Rupiah"],
            _after=export_data["Setelah Diskon"],
            _voucher_erl=export_data["Voucher ERL 100K"],
            _custom_voucher=export_data["DISKON CUSTOM Rp."],
            _total_voucher=export_data["Total Voucher Dialokasikan"],
            _brand_omzet=export_data["Omzet Brand"],
        ).groupby("Brand Laporan", dropna=False).agg(
            **{
                "Total Rupiah": ("_gross", "sum"),
                "Setelah Diskon": ("_after", "sum"),
                "Voucher ERL 100K": ("_voucher_erl", "sum"),
                "DISKON CUSTOM Rp.": ("_custom_voucher", "sum"),
                "Total Voucher Dialokasikan": ("_total_voucher", "sum"),
                "Omzet Brand": ("_brand_omzet", "sum"),
            }
        ).reset_index()
        brand_summary = brand_summary.merge(brand_money, on="Brand Laporan", how="left")
        brand_ws = _write_dataframe_with_style(
            writer, brand_summary, "Total per Brand",
            [
                "Total Rupiah", "Setelah Diskon", "Voucher ERL 100K",
                "DISKON CUSTOM Rp.", "Total Voucher Dialokasikan", "Omzet Brand",
            ],
        )
        brand_key_col = _excel_col(col_idx["Brand Laporan"])
        qty_key_col = _excel_col(col_idx["Quantity"])
        voucher_erl_data_col = _excel_col(voucher_erl_col)
        custom_voucher_data_col = _excel_col(custom_voucher_col)
        total_voucher_data_col = _excel_col(total_voucher_col)
        brand_omzet_data_col = _excel_col(brand_omzet_col)
        for r, row in enumerate(brand_summary.to_dict("records"), start=1):
            excel_r = r + 1
            brand_ws.write_formula(r, 1,
                f"=SUMIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r},Data!${qty_key_col}$2:${qty_key_col}${data_last})",
                qty_fmt, float(row["Qty"]))
            brand_ws.write_formula(r, 2,
                f"=COUNTIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r})",
                qty_fmt, float(row["Jumlah Baris"]))
            brand_ws.write_formula(r, 3,
                f"=SUMIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r},Data!${_excel_col(total_col)}$2:${_excel_col(total_col)}${data_last})",
                money_fmt, float(row["Total Rupiah"]))
            brand_ws.write_formula(r, 4,
                f"=SUMIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r},Data!${_excel_col(after_col)}$2:${_excel_col(after_col)}${data_last})",
                money_fmt, float(row["Setelah Diskon"]))
            brand_ws.write_formula(r, 5,
                f"=SUMIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r},Data!${voucher_erl_data_col}$2:${voucher_erl_data_col}${data_last})",
                money_fmt, float(row["Voucher ERL 100K"]))
            brand_ws.write_formula(r, 6,
                f"=SUMIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r},Data!${custom_voucher_data_col}$2:${custom_voucher_data_col}${data_last})",
                money_fmt, float(row["DISKON CUSTOM Rp."]))
            brand_ws.write_formula(r, 7,
                f"=SUMIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r},Data!${total_voucher_data_col}$2:${total_voucher_data_col}${data_last})",
                money_fmt, float(row["Total Voucher Dialokasikan"]))
            brand_ws.write_formula(r, 8,
                f"=SUMIF(Data!${brand_key_col}$2:${brand_key_col}${data_last},A{excel_r},Data!${brand_omzet_data_col}$2:${brand_omzet_data_col}${data_last})",
                money_fmt, float(row["Omzet Brand"]))
        brand_ws.set_column("A:A", 28)
        brand_ws.set_column("B:C", 14)
        brand_ws.set_column("D:I", 22)

        # ---------------- Total per Kategori ----------------
        category_summary = (
            export_data.groupby(["Category", "Tipe Produk"], dropna=False)
            .agg(Qty=("Quantity", "sum"), **{"Jumlah Baris": ("SKU", "size")})
            .reset_index()
        )
        category_money = export_data.assign(
            _gross=export_data["Total Rupiah"], _after=export_data["Setelah Diskon"]
        ).groupby(["Category", "Tipe Produk"], dropna=False).agg(
            **{"Total Rupiah": ("_gross", "sum"), "Setelah Diskon": ("_after", "sum")}
        ).reset_index()
        category_summary = category_summary.merge(category_money, on=["Category", "Tipe Produk"], how="left")
        category_ws = _write_dataframe_with_style(writer, category_summary,
            "Total per Kategori", ["Total Rupiah", "Setelah Diskon"])
        category_key_col = _excel_col(col_idx["Category"])
        type_key_col = _excel_col(col_idx["Tipe Produk"])
        for r, row in enumerate(category_summary.to_dict("records"), start=1):
            excel_r = r + 1
            category_ws.write_formula(r, 2,
                f"=SUMIFS(Data!${qty_key_col}$2:${qty_key_col}${data_last},Data!${category_key_col}$2:${category_key_col}${data_last},A{excel_r},Data!${type_key_col}$2:${type_key_col}${data_last},B{excel_r})",
                qty_fmt, float(row["Qty"]))
            category_ws.write_formula(r, 3,
                f"=COUNTIFS(Data!${category_key_col}$2:${category_key_col}${data_last},A{excel_r},Data!${type_key_col}$2:${type_key_col}${data_last},B{excel_r})",
                qty_fmt, float(row["Jumlah Baris"]))
            category_ws.write_formula(r, 4,
                f"=SUMIFS(Data!${_excel_col(total_col)}$2:${_excel_col(total_col)}${data_last},Data!${category_key_col}$2:${category_key_col}${data_last},A{excel_r},Data!${type_key_col}$2:${type_key_col}${data_last},B{excel_r})",
                money_fmt, float(row["Total Rupiah"]))
            category_ws.write_formula(r, 5,
                f"=SUMIFS(Data!${_excel_col(after_col)}$2:${_excel_col(after_col)}${data_last},Data!${category_key_col}$2:${category_key_col}${data_last},A{excel_r},Data!${type_key_col}$2:${type_key_col}${data_last},B{excel_r})",
                money_fmt, float(row["Setelah Diskon"]))

        # ---------------- Laporan WA ----------------
        wa = workbook.add_worksheet("Laporan WA")
        writer.sheets["Laporan WA"] = wa
        wa.merge_range("A1:D1", "LAPORAN WHATSAPP IBF", title_fmt)
        wa.write("A3", "Outlet sumber", label_fmt); wa.write("B3", outlet)
        wa.write("A4", "Periode kumulatif", label_fmt); wa.write("B4", period)
        wa.write("A5", "Acara", label_fmt); wa.write("B5", event_title)
        wa.write("A6", "Lokasi", label_fmt); wa.write("B6", event_location)
        wa.write("A8", "Ringkasan kumulatif", title_fmt)
        labels = [
            ("Buku - Qty", summary["Buku"]["qty"]),
            ("Buku - Total Rupiah", summary["Buku"]["gross"]),
            ("Buku - Setelah Diskon", summary["Buku"]["after"]),
            ("Merchandise - Qty", summary["Merchandise"]["qty"]),
            ("Merchandise - Total Rupiah", summary["Merchandise"]["gross"]),
            ("Merchandise - Setelah Diskon", summary["Merchandise"]["after"]),
            ("ATK - Qty", summary["ATK"]["qty"]),
            ("ATK - Total Rupiah", summary["ATK"]["gross"]),
            ("ATK - Setelah Diskon", summary["ATK"]["after"]),
            ("Custom Amount - Baris", summary["Custom Amount"]["rows"]),
            ("Custom Amount - Total Rupiah", summary["Custom Amount"]["gross"]),
            ("Custom Amount - Setelah Diskon", summary["Custom Amount"]["after"]),
            ("Total Qty", summary["Total"]["qty"]),
            ("Total Rupiah", summary["Total"]["gross"]),
            ("Total Setelah Diskon + Voucher", summary["Total"]["after"]),
            ("Voucher ERL 100K Dialokasikan", summary["Total"].get("voucher_erl_100k", 0.0)),
            ("DISKON CUSTOM Rp. Dialokasikan", summary["Total"].get("diskon_custom_rp", 0.0)),
            ("Transaksi", summary["Total"]["transactions"]),
            ("Refund penuh dihapus", len(matched_refunds)),
            ("Temuan perlu cek", len(issues)),
        ]
        for i, (label, value) in enumerate(labels, start=9):
            wa.write(i - 1, 0, label, label_fmt)
            wa.write(i - 1, 1, value, money_fmt if "Rupiah" in label or "Diskon" in label else qty_fmt)
        wa.write("A29", "Teks siap salin ke WhatsApp", title_fmt)
        wa_text_fmt = workbook.add_format({"text_wrap": True, "valign": "top", "border": 1})
        wa.merge_range("A30:H48", wa_text, wa_text_fmt)
        wa.set_column("A:A", 38)
        wa.set_column("B:B", 30)
        wa.set_column("C:H", 16)
        wa.set_row(29, 250)

        # ---------------- Pemeriksaan ----------------
        audit_rows = []
        if not matched_refunds.empty:
            for _, row in matched_refunds.iterrows():
                audit_rows.append({
                    "Jenis": "Refund penuh dihapus berpasangan",
                    "Tanggal": row.get("Tanggal refund", ""),
                    "No. Struk": row.get("No. Struk", ""),
                    "SKU": row.get("SKU", ""),
                    "Barang": row.get("Nama barang", ""),
                    "Keterangan": f"Qty jual {row.get('Qty penjualan')} | Qty refund {row.get('Qty refund')} | Penjualan dan refund sama-sama dikeluarkan.",
                })
        if not issues.empty:
            audit_rows.extend(issues.to_dict("records"))
        if custom_rows_count:
            audit_rows.append({
                "Jenis": "Custom Amount tidak diranking",
                "Tanggal": "",
                "No. Struk": "",
                "SKU": "",
                "Barang": "Custom Amount",
                "Keterangan": f"{custom_rows_count} baris. Nilai tetap dilaporkan di ringkasan.",
            })
        for label, tie in (("Seri Top 20 Qty", top_qty_tie), ("Seri Top 20 Rupiah", top_rupiah_tie)):
            if tie.get("excluded_tied", 0) > 0:
                audit_rows.append({
                    "Jenis": label,
                    "Tanggal": "",
                    "No. Struk": "",
                    "SKU": "",
                    "Barang": "",
                    "Keterangan": f"Nilai batas {tie['boundary_value']}; {tie['excluded_tied']} produk seri tidak masuk Top 20.",
                })
        if not audit_rows:
            audit_rows.append({
                "Jenis": "Tidak ada temuan",
                "Tanggal": "",
                "No. Struk": "",
                "SKU": "",
                "Barang": "",
                "Keterangan": "Tidak ada pengecualian yang terdeteksi.",
            })
        audit_df = pd.DataFrame(audit_rows)
        _write_dataframe_with_style(writer, audit_df, "Pemeriksaan")

    output.seek(0)
    return output.getvalue()


def _excel_col(index: int) -> str:
    """0-based index to Excel column letters."""
    result = ""
    n = index + 1
    while n:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def safe_file_part(value: str) -> str:
    """Make a readable Windows-safe file name fragment."""
    return re.sub(r"[^A-Za-z0-9_-]+", "_", str(value)).strip("_") or "Laporan"


def build_history_csv(raw: pd.DataFrame) -> bytes:
    """Simpan semua baris sumber termasuk Refund agar bisa dipakai sebagai riwayat.
    Refund yang datang pada hari berikutnya masih bisa dicocokkan dengan Payment lama.
    """
    return raw[MOKA_COLUMNS].to_csv(index=False).encode("utf-8-sig")


# ============================================================
# STREAMLIT APP
# ============================================================

st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
st.title("📊 " + APP_TITLE)
st.caption(
    "Unggah laporan Moka Report Item Details. Aplikasi membuat dua file Excel: "
    "Dengan ATK dan Tanpa ATK, lengkap dengan Best Seller harian dan kumulatif (Top 20 Qty serta Top 20 Rupiah), data transaksi, ringkasan brand/kategori, laporan WhatsApp, serta unduhan foto JPEG siap kirim untuk setiap tabel Best Seller."
)

with st.expander("Cara membuat laporan kumulatif setiap hari", expanded=True):
    st.markdown(
        """
        - **Hari pertama:** unggah laporan Moka untuk periode yang diinginkan.
        - **Hari berikutnya:** unggah file **Riwayat_Moka_Kumulatif.csv** hasil unduhan hari sebelumnya bersama CSV Moka terbaru.
        - Bila laporan Moka yang diunduh sudah mencakup sejak hari pertama sampai hari berjalan, cukup unggah laporan Moka tersebut saja.
        - Baris yang tumpang tindih antarfile akan dideduplikasi. Riwayat CSV menyimpan seluruh baris sumber agar refund di hari berikutnya masih dapat dicocokkan dengan penjualan sebelumnya.
        - File **bundling.xlsx** harus berada satu folder dengan aplikasi, memakai sheet **Bundling**.
        - Omzet per brand memasukkan alokasi **Voucher ERL 100K** dan **DISKON CUSTOM Rp.** yang dibulatkan per struk ke kelipatan Rp100.000. Jika kedua label muncul bersama, Rp100.000 Voucher ERL dikurangi dahulu dari total Discounts agar tidak dihitung ganda. Diskon **DISKON CUSTOM %** tidak ditambahkan kembali.
        - Penjualan paket dibagi ke produk penyusunnya menurut proporsi **Basic - Price** pada bundling.xlsx.
        """
    )

left, right = st.columns(2)
with left:
    history_files = st.file_uploader(
        "Riwayat transaksi kumulatif (opsional)",
        type=["csv"],
        accept_multiple_files=True,
        key="history_files",
        help="Unggah Riwayat_Moka_Kumulatif.csv dari proses sebelumnya bila laporan hari ini hanya berisi transaksi baru.",
    )
with right:
    current_files = st.file_uploader(
        "Laporan Moka terbaru (CSV; bisa lebih dari satu)",
        type=["csv"],
        accept_multiple_files=True,
        key="current_files",
        help="Pilih satu atau beberapa file Report Item Details dari Moka POS.",
    )

col1, col2 = st.columns(2)
with col1:
    event_title = st.text_input("Nama acara", value="Pameran IBF 2026")
with col2:
    event_location = st.text_input("Lokasi acara", value="JICC Senayan")

all_uploads = list(history_files or []) + list(current_files or [])
if all_uploads:
    try:
        raw, source_notes = combine_reports(all_uploads)
        if raw.empty:
            st.warning("File terbaca, tetapi tidak ada baris transaksi.")
        else:
            cleaned, matched_refunds, issues = clean_transactions(raw)

            # Add eligible voucher values back to receipt revenue, allocated to item rows.
            with_vouchers = allocate_receipt_vouchers(cleaned)

            # Expand sold bundle names into their master SKU components before brand summaries.
            bundling_definitions = load_bundling_definitions()
            expanded_data, bundle_issues, expanded_bundle_count = expand_bundle_sales(
                with_vouchers, bundling_definitions
            )
            if not bundle_issues.empty:
                issues = pd.concat([issues, bundle_issues], ignore_index=True)

            classified = classify_products(expanded_data)
            review_items = classified[classified["Perlu Dicek"]].copy()
            if not review_items.empty:
                review_issues = []
                review_unique = review_items[["Brand", "Items", "Category", "SKU", "Alasan Cek"]].drop_duplicates()
                for _, item in review_unique.iterrows():
                    review_issues.append({
                        "Jenis": "Brand/produk perlu dicek",
                        "Tanggal": "",
                        "No. Struk": "",
                        "SKU": item["SKU"],
                        "Barang": item["Items"],
                        "Keterangan": f"Brand: {item['Brand']} | Kategori: {item['Category']} | Alasan: {item['Alasan Cek']}",
                    })
                issues = pd.concat([issues, pd.DataFrame(review_issues)], ignore_index=True)
            period = format_date_range(raw)
            date_tag = report_date_tag(raw)
            outlet_values = sorted(set(normalize_text(raw["Outlet"])) - {""})
            outlet = ", ".join(outlet_values) if outlet_values else "-"

            parsed_transaction_dates = parse_moka_dates(classified["Date"]).dt.date

            raw_payment_mask = normalize_text(raw["Event Type"]).str.casefold().eq("payment")
            raw_payments = raw.loc[raw_payment_mask].copy()
            raw_payment_dates = parse_moka_dates(raw_payments["Date"]).dt.date
            # Pilihan hari mengacu pada semua tanggal Payment sumber, termasuk
            # tanggal ketika seluruh item akhirnya dikeluarkan karena refund penuh.
            available_days = sorted(d for d in raw_payment_dates.dropna().unique())
            if available_days:
                selected_daily_date = st.selectbox(
                    "Tanggal Best Seller Harian (default: hari terakhir)",
                    options=available_days,
                    index=len(available_days) - 1,
                    format_func=format_date_id,
                    help="Default adalah tanggal terbaru. Pilih tanggal lain untuk melihat Best Seller pada hari tersebut; Best Seller kumulatif tetap mencakup seluruh periode.",
                )
                daily_number = available_days.index(selected_daily_date) + 1
                daily_date_mask = parsed_transaction_dates.eq(selected_daily_date)
                first_report_date = available_days[0]
                last_report_date = available_days[-1]
                total_report_days = len(available_days)
                daily_transactions = int(
                    raw_payments.loc[raw_payment_dates.eq(selected_daily_date), "Receipt Number"].nunique()
                )
                cumulative_transactions = int(pd.DataFrame({
                    "Tanggal": raw_payment_dates,
                    "No. Struk": raw_payments["Receipt Number"],
                }).drop_duplicates().shape[0])
            else:
                selected_daily_date = None
                daily_number = 1
                daily_date_mask = pd.Series(True, index=classified.index)
                first_report_date = None
                last_report_date = None
                total_report_days = 1
                daily_transactions = int(raw_payments["Receipt Number"].nunique())
                cumulative_transactions = int(pd.DataFrame({
                    "Tanggal": raw_payment_dates,
                    "No. Struk": raw_payments["Receipt Number"],
                }).drop_duplicates().shape[0])

            st.subheader("Pemeriksaan file sumber")
            st.dataframe(pd.DataFrame(source_notes), use_container_width=True, hide_index=True)
            active_bundle_count = (
                int(bundling_definitions["Bundle Name"].nunique())
                if not bundling_definitions.empty else 0
            )
            st.caption(
                f"Database bundling aktif: {active_bundle_count} paket | "
                f"Baris penjualan paket yang diurai: {expanded_bundle_count}. "
                "Nilai paket dibagi ke SKU komponen berdasarkan proporsi Basic - Price master."
            )
            st.caption(
                "Omzet per brand mencakup Net Sales + Tax + alokasi Voucher ERL 100K "
                "dan DISKON CUSTOM Rp. (dibulatkan per struk ke kelipatan Rp100.000)."
            )
            metric1, metric2, metric3, metric4 = st.columns(4)
            metric1.metric("Baris sumber kumulatif", f"{len(raw):,}")
            metric2.metric("Payment setelah pembersihan", f"{len(classified):,}")
            metric3.metric("Pasangan refund dihapus", f"{len(matched_refunds):,}")
            metric4.metric("Temuan perlu dicek", f"{len(issues):,}")

            if not matched_refunds.empty:
                with st.expander("Refund penuh yang berhasil dicocokkan", expanded=False):
                    st.dataframe(matched_refunds, use_container_width=True, hide_index=True)
            if not issues.empty:
                st.warning("Ada refund/event/produk yang perlu diperiksa. File Excel tetap dibuat dan seluruh temuan dicantumkan pada sheet Pemeriksaan.")
                with st.expander("Lihat temuan yang perlu dicek", expanded=True):
                    st.dataframe(issues, use_container_width=True, hide_index=True)

            # Validasi/pengenalan brand dan item baru.
            if not review_items.empty:
                review_list = (
                    review_items[["Brand", "Items", "Category", "SKU", "Alasan Cek"]]
                    .drop_duplicates()
                    .sort_values(["Brand", "Items"], kind="mergesort")
                )
                with st.expander(f"Brand/barang yang perlu dicek ({len(review_list)} jenis)", expanded=False):
                    st.dataframe(review_list, use_container_width=True, hide_index=True)

            # Ruang lingkup file.
            scopes = {
                "Dengan ATK": classified.copy(),
                "Tanpa ATK": classified[~classified["Tipe Produk"].eq("ATK")].copy(),
            }

            st.subheader("Ringkasan penjualan")
            tabs = st.tabs(["Dengan ATK", "Tanpa ATK"])
            generated: dict[str, bytes] = {}
            for tab, (scope_name, scoped_data) in zip(tabs, scopes.items()):
                with tab:
                    # Data dan ranking kumulatif: seluruh tanggal dalam laporan.
                    agg = aggregate_sku(scoped_data)
                    top_qty, tie_qty = rank_top20(agg, "Qty")
                    top_rupiah, tie_rupiah = rank_top20(agg, "Total Rupiah")
                    summary = summarize_scope(scoped_data)
                    # Jumlah transaksi mengikuti seluruh struk Payment sumber,
                    # termasuk struk yang itemnya dihapus karena refund penuh.
                    summary["Total"]["transactions"] = cumulative_transactions

                    # Data dan ranking harian: default tanggal paling akhir yang tersedia.
                    if selected_daily_date is not None:
                        daily_scoped_data = scoped_data.loc[
                            daily_date_mask.reindex(scoped_data.index, fill_value=False)
                        ].copy()
                    else:
                        daily_scoped_data = scoped_data.copy()
                    daily_agg = aggregate_sku(daily_scoped_data)
                    daily_top_qty, daily_tie_qty = rank_top20(daily_agg, "Qty")
                    daily_top_rupiah, daily_tie_rupiah = rank_top20(daily_agg, "Total Rupiah")

                    st.markdown("#### Ringkasan seluruh periode")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("Qty total", f"{summary['Total']['qty']:,.0f}")
                    m2.metric("Total rupiah", rupiah(summary["Total"]["gross"]))
                    m3.metric("Setelah diskon", rupiah(summary["Total"]["after"]))
                    m4.metric("Transaksi", f"{summary['Total']['transactions']:,}")

                    split_rows = []
                    for product_type in ["Buku", "Merchandise", "ATK", "Custom Amount", "Perlu Cek"]:
                        item = summary[product_type]
                        split_rows.append({
                            "Tipe Produk": product_type,
                            "Jumlah Baris": item["rows"],
                            "Qty": item["qty"],
                            "Total Rupiah": item["gross"],
                            "Setelah Diskon": item["after"],
                        })
                    st.dataframe(pd.DataFrame(split_rows), use_container_width=True, hide_index=True)

                    daily_view_title = (
                        "Best Seller Hari Terakhir"
                        if selected_daily_date == last_report_date
                        else "Best Seller Harian"
                    )
                    st.markdown(
                        f"### {daily_view_title} — {format_date_id(selected_daily_date) if selected_daily_date is not None else 'Tanggal tidak tersedia'}"
                    )
                    if daily_scoped_data.empty:
                        st.info("Tidak ada transaksi produk pada tanggal yang dipilih.")
                    else:
                        daily_rank_tab1, daily_rank_tab2 = st.tabs([
                            "Top 20 Qty - Harian", "Top 20 Rupiah - Harian"
                        ])
                        daily_period_label = format_date_id(selected_daily_date) if selected_daily_date is not None else "Tanggal tidak tersedia"
                        daily_date_tag = pd.Timestamp(selected_daily_date).strftime("%d-%m-%Y") if selected_daily_date is not None else date_tag
                        with daily_rank_tab1:
                            st.dataframe(daily_top_qty, use_container_width=True, hide_index=True)
                            if daily_tie_qty["excluded_tied"]:
                                st.info(
                                    f"Seri di batas Top 20 Qty harian: "
                                    f"{daily_tie_qty['excluded_tied']} produk lain tidak masuk."
                                )
                            daily_qty_jpeg = build_best_seller_jpeg(
                                daily_top_qty, daily_view_title, event_title,
                                daily_period_label, scope_name, "Top 20 berdasarkan Qty",
                            )
                            st.download_button(
                                "⬇️ Download Foto JPEG - Top 20 Qty Harian",
                                data=daily_qty_jpeg,
                                file_name=f"BestSeller_{safe_file_part(scope_name)}_Harian_{daily_date_tag}_Top20_Qty.jpg",
                                mime="image/jpeg",
                                key=f"jpeg_daily_qty_{scope_name}",
                            )
                        with daily_rank_tab2:
                            st.dataframe(daily_top_rupiah, use_container_width=True, hide_index=True)
                            if daily_tie_rupiah["excluded_tied"]:
                                st.info(
                                    f"Seri di batas Top 20 Rupiah harian: "
                                    f"{daily_tie_rupiah['excluded_tied']} produk lain tidak masuk."
                                )
                            daily_rupiah_jpeg = build_best_seller_jpeg(
                                daily_top_rupiah, daily_view_title, event_title,
                                daily_period_label, scope_name, "Top 20 berdasarkan Total Rupiah (Nett)",
                            )
                            st.download_button(
                                "⬇️ Download Foto JPEG - Top 20 Rupiah Harian",
                                data=daily_rupiah_jpeg,
                                file_name=f"BestSeller_{safe_file_part(scope_name)}_Harian_{daily_date_tag}_Top20_Rupiah.jpg",
                                mime="image/jpeg",
                                key=f"jpeg_daily_rupiah_{scope_name}",
                            )

                    st.markdown("### Best Seller Seluruh Hari Penjualan")
                    cumulative_rank_tab1, cumulative_rank_tab2 = st.tabs([
                        "Top 20 Qty - Kumulatif", "Top 20 Rupiah - Kumulatif"
                    ])
                    cumulative_period_label = format_date_span(first_report_date, last_report_date) if first_report_date is not None and last_report_date is not None else period
                    cumulative_date_tag = (
                        f"{pd.Timestamp(first_report_date).strftime('%d-%m-%Y')}_sd_{pd.Timestamp(last_report_date).strftime('%d-%m-%Y')}"
                        if first_report_date is not None and last_report_date is not None else date_tag
                    )
                    with cumulative_rank_tab1:
                        st.dataframe(top_qty, use_container_width=True, hide_index=True)
                        if tie_qty["excluded_tied"]:
                            st.info(
                                f"Seri di batas Top 20 Qty kumulatif: "
                                f"{tie_qty['excluded_tied']} produk lain tidak masuk."
                            )
                        cumulative_qty_jpeg = build_best_seller_jpeg(
                            top_qty, "Best Seller Seluruh Hari Penjualan", event_title,
                            cumulative_period_label, scope_name, "Top 20 berdasarkan Qty",
                        )
                        st.download_button(
                            "⬇️ Download Foto JPEG - Top 20 Qty Kumulatif",
                            data=cumulative_qty_jpeg,
                            file_name=f"BestSeller_{safe_file_part(scope_name)}_Kumulatif_{cumulative_date_tag}_Top20_Qty.jpg",
                            mime="image/jpeg",
                            key=f"jpeg_cumulative_qty_{scope_name}",
                        )
                    with cumulative_rank_tab2:
                        st.dataframe(top_rupiah, use_container_width=True, hide_index=True)
                        if tie_rupiah["excluded_tied"]:
                            st.info(
                                f"Seri di batas Top 20 Rupiah kumulatif: "
                                f"{tie_rupiah['excluded_tied']} produk lain tidak masuk."
                            )
                        cumulative_rupiah_jpeg = build_best_seller_jpeg(
                            top_rupiah, "Best Seller Seluruh Hari Penjualan", event_title,
                            cumulative_period_label, scope_name, "Top 20 berdasarkan Total Rupiah (Nett)",
                        )
                        st.download_button(
                            "⬇️ Download Foto JPEG - Top 20 Rupiah Kumulatif",
                            data=cumulative_rupiah_jpeg,
                            file_name=f"BestSeller_{safe_file_part(scope_name)}_Kumulatif_{cumulative_date_tag}_Top20_Rupiah.jpg",
                            mime="image/jpeg",
                            key=f"jpeg_cumulative_rupiah_{scope_name}",
                        )

                    daily_summary = summarize_scope(daily_scoped_data)
                    daily_summary["Total"]["transactions"] = daily_transactions
                    wa_text = build_wa_text(
                        daily_summary,
                        summary,
                        daily_number,
                        total_report_days,
                        selected_daily_date if selected_daily_date is not None else datetime.now().date(),
                        first_report_date if first_report_date is not None else datetime.now().date(),
                        last_report_date if last_report_date is not None else datetime.now().date(),
                        event_title,
                        event_location,
                        daily_transactions,
                        cumulative_transactions,
                    )
                    # Refresh the WhatsApp widget whenever the generated report changes.
                    # Streamlit otherwise keeps the old value for a stable widget key
                    # across reruns, even when the underlying calculations are updated.
                    wa_key = f"wa_{scope_name}"
                    if st.session_state.get(wa_key) != wa_text:
                        st.session_state[wa_key] = wa_text
                    st.text_area(
                        f"Laporan WhatsApp - {scope_name}",
                        height=440,
                        key=wa_key,
                    )

                    generated[scope_name] = build_excel(
                        scoped_data, top_qty, top_rupiah, summary, period, outlet,
                        event_title, event_location, wa_text,
                        matched_refunds, issues,
                        int(scoped_data["Items"].astype(str).str.strip().str.casefold().eq("custom amount").sum()),
                        tie_qty, tie_rupiah,
                    )

            st.subheader("Unduh hasil")
            dl1, dl2, dl3 = st.columns(3)
            with dl1:
                st.download_button(
                    "⬇️ Excel Dengan ATK",
                    data=generated["Dengan ATK"],
                    file_name=f"Top20_Dengan_ATK_{date_tag}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            with dl2:
                st.download_button(
                    "⬇️ Excel Tanpa ATK",
                    data=generated["Tanpa ATK"],
                    file_name=f"Top20_Tanpa_ATK_{date_tag}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            with dl3:
                st.download_button(
                    "⬇️ Riwayat Moka Kumulatif (CSV)",
                    data=build_history_csv(raw),
                    file_name=f"Riwayat_Moka_Kumulatif_{date_tag}.csv",
                    mime="text/csv",
                    use_container_width=True,
                )

            st.caption(
                "Penting: untuk laporan hari berikutnya, unggah Riwayat_Moka_Kumulatif.csv dari hari ini "
                "bersama laporan Moka terbaru. Jika laporan Moka sudah mencakup seluruh tanggal sejak hari pertama, "
                "unggah laporan kumulatif Moka itu saja."
            )

    except Exception as exc:
        st.error(f"Gagal mengolah laporan: {exc}")
        st.exception(exc)
else:
    st.info("Unggah laporan Moka Report Item Details untuk mulai mengolah data.")
