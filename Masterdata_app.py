import io
import math
import os
import re
import tempfile
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from copy import copy
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import gdown
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo
import pandas as pd
from pypdf import PdfReader
import streamlit as st

st.set_page_config(page_title="Saikrupa Auto Invoice Data Extractor", page_icon="⚡", layout="wide")
st.title("⚡ Saikrupa PDF to Auto-Invoice Excel Extractor")
st.caption("Auto-Expanding Trip Dispatch (40–100+ Trips) • 10,000 Rows Table with Auto-Fill on Insert • Zero #REF! Errors")

DEFAULT_TEMPLATE_FILE = "Single-Page_Tax_Invoice_Saikrupa_Enterprises-v2.xlsx"

DATE_PAT = r"(?:\d{1,2}[-/\.](?:[A-Za-z]{3,9}|\d{1,2})[-/\.]\d{2,4})"
MONTH_YR_PAT = r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*[-\s/]?\d{2,4}\b"
NUM_PAT = r"\d+(?:,\d+)*(?:\.\d+)?"
VEH_PAT = r"\b(?:[A-Z]{2}\s*-?\s*\d{1,2}\s*-?\s*[A-Z]{1,3}\s*-?\s*\d{1,4}|[A-Z]{2,3}\s*-?\s*\d{3,4})\b"
METAL_PAT = (
    r"\b(?:"
    r"\d{1,2}\s*MM(?:\s*(?:METAL|AGGREGATE|KAPCHI|GRIT))?"
    r"|C\.?\s*SAND|M\.?\s*SAND|R\.?\s*SAND|P\.?\s*SAND"
    r"|CRUSH(?:ED)?\s*SAND|WASH(?:ED)?\s*SAND|RIVER\s*SAND|PLASTER\s*SAND"
    r"|G\.?\s*S\.?\s*B\.?|W\.?\s*M\.?\s*M\.?"
    r"|STONE\s*DUST|CRUSH\s*DUST|DUST"
    r"|RUBBLE|MURUM|KAPCHI|SOLING|BOULDER|WATER|METAL|AGGREGATE"
    r")\b"
)

SALES_COLUMNS = [
    "Invoice No.",
    "Invoice Date",
    "Party Name",
    "Dispatch Date",
    "Challan No.",
    "Vehicle No.",
    "Material / Metal",
    "HSN Code",
    "Qty (Ton)",
    "Rate (₹/Ton)",
    "Royalty Brass",
    "Taxable Amount (₹)",
    "Remarks",
]

PARTY_COLUMNS = [
    "Party Name",
    "Billing Address",
    "Shipping Address",
    "GSTIN / PAN",
    "State",
    "State Code",
]

MISSING_COLUMNS = ["Missing / Expected Bill No", "Status", "PDF Printed Bill No", "Party Name", "Source File"]


def parse_date_obj(raw) -> Optional[datetime]:
    if raw is None or (isinstance(raw, float) and math.isnan(raw)):
        return None
    if isinstance(raw, datetime):
        return raw
    s = str(raw).strip().replace(".", "-").replace("/", "-")
    if not s or s.lower() == "nan":
        return None
    for fmt in ("%d-%m-%Y", "%d-%m-%y", "%d-%b-%y", "%d-%b-%Y", "%d-%B-%y", "%d-%B-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def format_date_str(dt: Optional[datetime]) -> str:
    return dt.strftime("%d-%b-%Y") if isinstance(dt, datetime) else ""


def normalize_state(state_str: str) -> str:
    if not state_str:
        return ""
    cleaned = re.sub(r"[^a-zA-Z\s]", "", state_str).strip()
    return "Maharashtra" if "maharas" in cleaned.lower() else cleaned.title()


def normalize_metal(metal_str: str) -> str:
    if not metal_str:
        return ""
    m = re.sub(r"\s+", " ", metal_str.strip().upper())
    m = re.sub(r"^(\d+)\s*MM$", r"\1 MM", m)
    m = re.sub(r"^C\.?\s*SAND$", "C. SAND", m)
    m = re.sub(r"^M\.?\s*SAND$", "M. SAND", m)
    m = re.sub(r"^R\.?\s*SAND$", "R. SAND", m)
    m = re.sub(r"^G\.?\s*S\.?\s*B\.?$", "GSB", m)
    return m


def to_float(val: str) -> float:
    return float(str(val).replace(",", "").strip())


def extract_bill_number_int(bill_no) -> Optional[int]:
    digits = re.findall(r"\d+", str(bill_no))
    return int(digits[-1]) if digits else None


def clean_invoice_no_val(bill_no):
    if pd.isna(bill_no):
        return ""
    s = str(bill_no).strip()
    if re.fullmatch(r"\d+\.0+", s):
        return int(float(s))
    if s.isdigit():
        return int(s)
    return s


def clean_challan_val(ch_no):
    if ch_no is None or pd.isna(ch_no):
        return None
    s = str(ch_no).strip()
    if not s or s.lower() == "nan":
        return None
    if re.fullmatch(r"\d+\.0+", s):
        return int(float(s))
    if s.isdigit():
        return int(s)
    return s


def extract_filename_bill_int(filename: str) -> Optional[int]:
    m = re.match(r"^\s*(\d+)", str(filename).strip())
    return int(m.group(1)) if m else None


def extract_header_dispatch_fallback(p1_lines: List[str]) -> Tuple[str, str, str]:
    h_date, h_challan, h_veh = "", "", ""
    for line in p1_lines[:25]:
        if not h_challan:
            m_ch = re.search(r"Challan\s*No\.?\s*[:\-]?\s*([A-Za-z0-9/\-]+)", line, re.IGNORECASE)
            if m_ch and "attach" not in m_ch.group(1).lower():
                h_challan = m_ch.group(1).strip()
        if not h_date:
            m_dt = re.search(r"Challan\s*Date\s*[:\-]?\s*(" + DATE_PAT + r")", line, re.IGNORECASE)
            if m_dt:
                h_date = m_dt.group(1).strip()
        if not h_veh:
            m_vh = re.search(r"Vehic(?:le|al)\s*No\.?\s*[:\-]?\s*(.+?)(?:\s{3,}|$)", line, re.IGNORECASE)
            if m_vh and "attach" not in m_vh.group(1).lower():
                val = m_vh.group(1).strip()
                if val:
                    h_veh = re.sub(r"\s+", " ", val.upper())
    return h_date, h_challan, h_veh


def extract_dispatch_fields_smart(text: str) -> Tuple[str, str, str, str]:
    work = text.strip()

    d_date = ""
    m_dt = re.search(DATE_PAT, work)
    if m_dt:
        d_date = m_dt.group(0).strip()
        work = (work[: m_dt.start()] + "  " + work[m_dt.end() :]).strip()

    work = re.sub(MONTH_YR_PAT, "  ", work, flags=re.IGNORECASE).strip()

    metal_raw = ""
    m_met = re.search(METAL_PAT, work, re.IGNORECASE)
    if m_met:
        metal_raw = m_met.group(0).strip()
        work = (work[: m_met.start()] + "  " + work[m_met.end() :]).strip()

    veh_no = ""
    m_vh = re.search(VEH_PAT, work, re.IGNORECASE)
    if m_vh:
        veh_no = re.sub(r"\s+", " ", m_vh.group(0).strip().upper())
        work = (work[: m_vh.start()] + "  " + work[m_vh.end() :]).strip()

    rem_tokens = [c.strip() for c in re.split(r"\s{2,}", work) if c.strip()]
    challan_no = ""
    extra_metal_parts = []

    for tok in rem_tokens:
        if re.fullmatch(r"\d+(?:[/\-]\d+)?", tok):
            if not challan_no:
                challan_no = tok
        elif not veh_no and re.search(r"[A-Za-z]", tok) and re.search(r"\d", tok) and len(tok) <= 14:
            veh_no = re.sub(r"\s+", " ", tok.upper())
        else:
            extra_metal_parts.append(tok)

    if not metal_raw and extra_metal_parts:
        candidate = " ".join(extra_metal_parts).strip()
        m_after = re.match(r"^(.+?[A-Za-z].*?)\s+(\d+)$", candidate)
        m_before = re.match(r"^(\d+)\s+(.+?[A-Za-z].*)$", candidate)
        if m_after and not challan_no:
            metal_raw = m_after.group(1).strip()
            challan_no = m_after.group(2).strip()
        elif m_before and not challan_no:
            challan_no = m_before.group(1).strip()
            metal_raw = m_before.group(2).strip()
        else:
            metal_raw = candidate

    return d_date, challan_no, veh_no, normalize_metal(metal_raw)


def parse_pdf_for_auto_generator(pdf_bytes: bytes, source_filename: str) -> Tuple[List[dict], Optional[dict]]:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    if not reader.pages:
        raise ValueError("PDF me koi page nahi mila.")

    p1_text = reader.pages[0].extract_text(extraction_mode="layout") or ""
    if not p1_text.strip():
        raise ValueError("Is PDF me readable text nahi hai (scanned image PDF ho sakta hai).")

    p1_lines = p1_text.splitlines()
    hdr_date, hdr_challan, hdr_veh = extract_header_dispatch_fallback(p1_lines)

    # 1. Bill No & Invoice Date
    bill_no, inv_date_raw, bill_no_idx = "", "", None
    for idx, line in enumerate(p1_lines):
        if not bill_no:
            m_bill = re.search(r"Bill\s*No\.?\s*[:\-]?\s*([A-Za-z0-9/\-]+)", line, re.IGNORECASE)
            if m_bill:
                bill_no, bill_no_idx = m_bill.group(1).strip(), idx
        if not inv_date_raw:
            m_date = re.search(r"Date\s*[:\-]?\s*(" + DATE_PAT + r")", line, re.IGNORECASE)
            if m_date:
                inv_date_raw = m_date.group(1).strip()
    if not bill_no:
        m_fn = re.match(r"^\s*(\d+)", source_filename)
        if m_fn:
            bill_no = m_fn.group(1)

    inv_dt_obj = parse_date_obj(inv_date_raw)
    inv_date_str = format_date_str(inv_dt_obj) or inv_date_raw

    # 2. Party Details
    bill_to_idx, gst_idx, ship_col = None, None, None
    for idx, line in enumerate(p1_lines):
        if bill_to_idx is None and re.search(r"Bill\s*To", line, re.IGNORECASE):
            bill_to_idx = idx
        if gst_idx is None and re.search(r"GST\s*NO", line, re.IGNORECASE):
            gst_idx = idx
            break
    if bill_to_idx is None and bill_no_idx is not None:
        bill_to_idx = bill_no_idx

    bill_to_lines, shipping_lines = [], []
    if bill_to_idx is not None and gst_idx is not None:
        for line in p1_lines[bill_to_idx:gst_idx]:
            m_ship = re.search(r"Shipping\s*Ad+ress?\s*[:\-]?", line, re.IGNORECASE)
            if m_ship:
                ship_col = m_ship.start()
                after = line[m_ship.end():].strip()
                if after:
                    shipping_lines.append(after)
                break
        for line in p1_lines[bill_to_idx + 1 : gst_idx]:
            if not line.strip():
                continue
            if ship_col is not None and len(line) > ship_col:
                left_part = line[:ship_col].strip()
                right_part = re.sub(r"^Shipping\s*Ad+ress?\s*[:\-]?\s*", "", line[ship_col:].strip(), flags=re.IGNORECASE).strip()
                if left_part:
                    bill_to_lines.append(left_part)
                if right_part:
                    shipping_lines.append(right_part)
            else:
                left_part = re.sub(r"Shipping\s*Ad+ress?\s*[:\-]?.*$", "", line, flags=re.IGNORECASE).strip()
                if left_part:
                    bill_to_lines.append(left_part)

    party_name = bill_to_lines[0] if bill_to_lines else ""
    billing_address = ", ".join(bill_to_lines[1:]) if len(bill_to_lines) > 1 else ""
    shipping_address = ", ".join(shipping_lines) or billing_address

    # 3. GSTIN / PAN, State & State Code
    gstin_pan, state = "", ""
    if gst_idx is not None:
        gst_line = p1_lines[gst_idx]
        m_gstin = re.search(r"\b(\d{2}[A-Z]{5}\d{4}[A-Z][0-9A-Z]{1,3})\b", gst_line)
        m_pan = re.search(r"\b([A-Z]{5}\d{4}[A-Z])\b", gst_line)
        parts = re.split(r"\s{3,}", gst_line.strip())
        if m_gstin:
            gstin_pan = m_gstin.group(1).strip()
        elif m_pan:
            gstin_pan = m_pan.group(1).strip()
        elif parts:
            left_gst = re.sub(r"^GST\s*NO\.?\s*/?\s*PAN\s*NO\.?\s*[:\-]*\s*", "", parts[0], flags=re.IGNORECASE).strip()
            gstin_pan = re.sub(r"^(?:GST|PAN)\s*No\.?\s*[:\-]*\s*", "", left_gst, flags=re.IGNORECASE).strip()
        if len(parts) >= 2 and parts[-1].strip() != gstin_pan:
            state = normalize_state(parts[-1].strip())

    state_code = ""
    if re.match(r"^\d{2}[A-Z]{5}", gstin_pan):
        state_code = gstin_pan[:2]
    if not state and state_code == "27":
        state = "Maharashtra"
    if not state_code and state.lower() == "maharashtra":
        state_code = "27"

    party_record = None
    if party_name:
        party_record = {
            "Party Name": party_name,
            "Billing Address": billing_address,
            "Shipping Address": shipping_address,
            "GSTIN / PAN": gstin_pan,
            "State": state,
            "State Code": int(state_code) if state_code.isdigit() else state_code,
        }

    # 4. HSN Code
    hsn_code = ""
    for line in p1_lines:
        m_hsn = re.search(r"HSN\s*CODE\.?\s*[:\-]?\s*([0-9]+)", line, re.IGNORECASE)
        if m_hsn:
            hsn_code = m_hsn.group(1).strip()
            break

    # 5. Extract Page 1 Table Rows
    tbl_start, tbl_end = None, None
    for idx, line in enumerate(p1_lines):
        if tbl_start is None and (
            re.search(r"Product\s*Descriptions?", line, re.IGNORECASE)
            or (re.search(r"VEHIC", line, re.IGNORECASE) and re.search(r"METAL", line, re.IGNORECASE))
        ):
            tbl_start = idx + 1
        elif tbl_start is not None and (
            re.search(r"HSN\s*CODE", line, re.IGNORECASE)
            or re.search(r"Gross\s*Total", line, re.IGNORECASE)
            or re.search(r"Amount\s*Chag?eable", line, re.IGNORECASE)
        ):
            tbl_end = idx
            break

    summary_rates: Dict[str, float] = {}
    p1_dispatch_rows: List[dict] = []
    p1_summary_rows: List[dict] = []

    if tbl_start is not None:
        for line in p1_lines[tbl_start : (tbl_end if tbl_end else len(p1_lines))]:
            s = line.strip()
            if not s or re.search(r"VEHIC|CH\.?\s*NO|METAL\s+TON", s, re.IGNORECASE):
                continue

            m_tail = re.match(rf"^(.+?)\s+({NUM_PAT})\s+({NUM_PAT})\s+({NUM_PAT})$", s)
            if not m_tail:
                continue

            left_str, ton_s, rate_s, _ = m_tail.groups()
            ton_val, rate_val = to_float(ton_s), to_float(rate_s)
            d_date, challan_no, veh_no, metal_norm = extract_dispatch_fields_smart(left_str)

            if not metal_norm:
                continue
            summary_rates[metal_norm] = rate_val

            if d_date or veh_no or challan_no:
                p1_dispatch_rows.append({
                    "dispatch_date": d_date or hdr_date,
                    "challan_no": challan_no or hdr_challan,
                    "vehicle_no": veh_no or hdr_veh,
                    "metal_type": metal_norm,
                    "ton": ton_val,
                    "rate": rate_val,
                })
            else:
                p1_summary_rows.append({
                    "dispatch_date": hdr_date,
                    "challan_no": hdr_challan,
                    "vehicle_no": hdr_veh,
                    "metal_type": metal_norm,
                    "ton": ton_val,
                    "rate": rate_val,
                })

    # 6. Extract Page 2+ Challan / Dispatch Table (even if Date/Challan/Vehicle missing)
    p2_dispatch_rows: List[dict] = []
    for page in reader.pages[1:]:
        p_text = page.extract_text(extraction_mode="layout") or ""
        for line in p_text.splitlines():
            s = line.strip()
            if not s or re.search(r"Sr\.?\s*No|VEHIC|TOTAL|METAL\s+TON|PAGE|DATE\s+CH", s, re.IGNORECASE):
                continue

            m_ton_end = re.search(rf"\s+({NUM_PAT})$", s)
            if not m_ton_end:
                continue

            ton_val = to_float(m_ton_end.group(1))
            m_dt = re.search(DATE_PAT, s)

            if m_dt and m_dt.start() < m_ton_end.start():
                dispatch_slice = s[m_dt.start() : m_ton_end.start()].strip()
            else:
                dispatch_slice = re.sub(r"^\d+\s{2,}", "", s[: m_ton_end.start()].strip()).strip()

            if not dispatch_slice:
                continue

            d_date, challan_no, veh_no, metal_norm = extract_dispatch_fields_smart(dispatch_slice)
            if metal_norm or d_date or veh_no or challan_no:
                p2_dispatch_rows.append({
                    "dispatch_date": d_date,
                    "challan_no": challan_no,
                    "vehicle_no": veh_no,
                    "metal_type": metal_norm,
                    "ton": ton_val,
                    "rate": summary_rates.get(metal_norm, 0.0),
                })

    if p2_dispatch_rows:
        final_trips = p2_dispatch_rows
    elif p1_dispatch_rows:
        final_trips = p1_summary_rows + p1_dispatch_rows
    else:
        final_trips = p1_summary_rows

    inv_no_val = clean_invoice_no_val(bill_no)
    rows = []
    for t in final_trips:
        ton = round(float(t["ton"]), 2)
        rate = round(float(t["rate"]), 2)
        d_dt = parse_date_obj(t["dispatch_date"])
        rows.append({
            "Invoice No.": inv_no_val,
            "Invoice Date": inv_date_str,
            "Party Name": party_name,
            "Dispatch Date": format_date_str(d_dt) or t["dispatch_date"],
            "Challan No.": clean_challan_val(t["challan_no"]),
            "Vehicle No.": t["vehicle_no"],
            "Material / Metal": t["metal_type"],
            "HSN Code": hsn_code,
            "Qty (Ton)": ton,
            "Rate (₹/Ton)": rate,
            "Royalty Brass": None,
            "Taxable Amount (₹)": round(ton * rate, 2),
            "Remarks": "",
        })

    if not rows:
        rows.append({
            "Invoice No.": inv_no_val,
            "Invoice Date": inv_date_str,
            "Party Name": party_name,
            "Dispatch Date": "",
            "Challan No.": None,
            "Vehicle No.": "",
            "Material / Metal": "",
            "HSN Code": hsn_code,
            "Qty (Ton)": 0.0,
            "Rate (₹/Ton)": 0.0,
            "Royalty Brass": None,
            "Taxable Amount (₹)": 0.0,
            "Remarks": "",
        })

    return rows, party_record


def download_from_gdrive(url: str) -> List[Tuple[str, bytes]]:
    pdf_list = []
    with tempfile.TemporaryDirectory() as tmpdir:
        out_path = gdown.download(url=url.strip(), output=os.path.join(tmpdir, "downloaded_file"), quiet=True, fuzzy=True)
        if not out_path or not os.path.exists(out_path):
            raise ValueError("Google Drive se file download nahi ho payi. Check karein ki link 'Anyone with the link' par set hai.")
        with open(out_path, "rb") as f:
            raw_bytes = f.read()
        if raw_bytes[:2] == b"PK":
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                for zname in zf.namelist():
                    if zname.lower().endswith(".pdf") and not zname.startswith("__MACOSX"):
                        clean_name = zname.split("/")[-1]
                        if clean_name:
                            pdf_list.append((clean_name, zf.read(zname)))
        elif raw_bytes[:4] == b"%PDF":
            pdf_list.append((os.path.basename(out_path) + ".pdf", raw_bytes))
        else:
            raise ValueError("Downloaded file valid ZIP ya PDF nahi hai.")
    return pdf_list


def extract_pdfs_from_uploads(uploaded_files) -> List[Tuple[str, bytes]]:
    pdf_list = []
    for f in uploaded_files:
        name, raw_bytes = f.name, f.getvalue()
        if name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                for zname in zf.namelist():
                    if zname.lower().endswith(".pdf") and not zname.startswith("__MACOSX"):
                        clean_name = zname.split("/")[-1]
                        if clean_name:
                            pdf_list.append((clean_name, zf.read(zname)))
        elif name.lower().endswith(".pdf"):
            pdf_list.append((name, raw_bytes))
    return pdf_list


def sort_sales_df(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "Invoice No." not in df.columns:
        return df
    sort_keys = df["Invoice No."].apply(lambda x: extract_bill_number_int(x) or 0)
    return df.assign(_k=sort_keys).sort_values(by="_k", ascending=True, kind="mergesort").drop(columns=["_k"]).reset_index(drop=True)


def process_pdf_batch(pdf_items: List[Tuple[str, bytes]], overwrite_duplicates: bool):
    total_pdfs = len(pdf_items)
    if total_pdfs == 0:
        st.warning("Koi valid PDF file nahi mili.")
        return

    existing_bills = set()
    if not st.session_state.sales_df.empty and "Invoice No." in st.session_state.sales_df.columns:
        existing_bills = set(st.session_state.sales_df["Invoice No."].astype(str).str.strip())

    new_sales, new_parties, new_skipped, skipped_files, error_files = [], [], [], [], []
    added_bills = 0
    progress_bar, status_text = st.progress(0), st.empty()

    parsed_results = []
    with ThreadPoolExecutor(max_workers=8) as executor:
        futures = {executor.submit(parse_pdf_for_auto_generator, fbytes, fname): fname for fname, fbytes in pdf_items}
        for done_idx, future in enumerate(as_completed(futures), start=1):
            fname = futures[future]
            try:
                s_rows, p_rec = future.result()
                parsed_results.append((fname, s_rows, p_rec, None))
            except Exception as e:
                parsed_results.append((fname, None, None, str(e)))
            progress_bar.progress(done_idx / total_pdfs)
            status_text.text(f"Extracted {done_idx}/{total_pdfs} files...")

    status_text.empty()
    progress_bar.empty()
    parsed_results.sort(key=lambda x: x[0])

    for fname, s_rows, p_rec, err in parsed_results:
        if err:
            error_files.append(f"{fname}: {err}")
            continue
        if p_rec:
            new_parties.append(p_rec)

        bill_no_str = str(s_rows[0]["Invoice No."]).strip()
        if bill_no_str in existing_bills and not overwrite_duplicates:
            skipped_files.append(f"{fname} (Invoice No: {bill_no_str})")
            fn_num = extract_filename_bill_int(fname)
            new_skipped.append({
                "Missing / Expected Bill No": f"{fn_num:02d}" if fn_num is not None else bill_no_str,
                "Status": f"Duplicate/Wrong Bill No inside PDF (Printed: {bill_no_str})",
                "PDF Printed Bill No": bill_no_str,
                "Party Name": s_rows[0]["Party Name"],
                "Source File": fname,
            })
        else:
            if bill_no_str in existing_bills and overwrite_duplicates:
                st.session_state.sales_df = st.session_state.sales_df[
                    st.session_state.sales_df["Invoice No."].astype(str).str.strip() != bill_no_str
                ]
            new_sales.extend(s_rows)
            existing_bills.add(bill_no_str)
            added_bills += 1

    if new_sales:
        st.session_state.sales_df = sort_sales_df(
            pd.concat([st.session_state.sales_df, pd.DataFrame(new_sales)], ignore_index=True)
        )[SALES_COLUMNS]
        st.success(f"✅ {added_bills} naye invoices ({len(new_sales)} trips) `Sales_Data` me add ho gaye!")

    if new_parties:
        combined_parties = pd.concat([st.session_state.party_df, pd.DataFrame(new_parties)], ignore_index=True)
        combined_parties = combined_parties.drop_duplicates(subset=["Party Name"], keep="first").reset_index(drop=True)
        st.session_state.party_df = combined_parties[PARTY_COLUMNS]

    if new_skipped:
        st.session_state.skipped_df = pd.concat(
            [st.session_state.skipped_df, pd.DataFrame(new_skipped)], ignore_index=True
        ).drop_duplicates(subset=["Source File"])[MISSING_COLUMNS]

    if skipped_files:
        st.info("⏭️ Duplicate/mismatch files skip kiye gaye: " + ", ".join(skipped_files))
    if error_files:
        with st.expander(f"⚠️ {len(error_files)} files me issue aaya"):
            for err in error_files:
                st.write(err)


def find_missing_invoices(sales_df: pd.DataFrame, skipped_df: pd.DataFrame) -> pd.DataFrame:
    if sales_df.empty or "Invoice No." not in sales_df.columns:
        return pd.DataFrame(columns=MISSING_COLUMNS)
    valid_nums = sales_df["Invoice No."].apply(extract_bill_number_int).dropna().astype(int).unique().tolist()
    if not valid_nums:
        return pd.DataFrame(columns=MISSING_COLUMNS)

    existing_set = set(valid_nums)
    start_num = 1 if min(valid_nums) > 1 else min(valid_nums)
    missing_nums = [n for n in range(start_num, max(valid_nums) + 1) if n not in existing_set]

    skip_map = {}
    if not skipped_df.empty:
        for _, r in skipped_df.iterrows():
            exp_num = extract_bill_number_int(r.get("Missing / Expected Bill No", ""))
            if exp_num is not None:
                skip_map[exp_num] = r.to_dict()

    out = []
    for m in missing_nums:
        if m in skip_map:
            out.append(skip_map[m])
        else:
            out.append({
                "Missing / Expected Bill No": f"{m:02d}",
                "Status": "PDF Not Uploaded",
                "PDF Printed Bill No": "",
                "Party Name": "",
                "Source File": "",
            })
    return pd.DataFrame(out)[MISSING_COLUMNS] if out else pd.DataFrame(columns=MISSING_COLUMNS)


def automate_single_page_tax_invoice(ws_inv, first_inv_no, max_sales_row: int, max_trips_in_data: int = 22):
    """
    Auto-expands Trip-Wise Dispatch rows dynamically (minimum 20 rows = 40 trips,
    and expands further if any invoice has 40, 60, 80+ trips) and shifts footer merges cleanly.
    """
    R = max(max_sales_row, 10005)
    yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    # Dynamically detect where the footer currently starts (works even if re-uploading an expanded file)
    curr_footer_row = 38
    for r_scan in range(26, ws_inv.max_row + 1):
        val_a = str(ws_inv.cell(r_scan, 1).value or "").upper()
        if "TOTAL AMOUNT CHARGEABLE" in val_a:
            curr_footer_row = r_scan
            break

    curr_dispatch_rows = max(11, curr_footer_row - 27)  # Row 26 to (curr_footer_row - 2)
    last_disp_row = 25 + curr_dispatch_rows             # Normally Row 36
    needed_rows = max(20, math.ceil(max_trips_in_data / 2) + 5)  # Min 40 trips capacity
    extra_rows = max(0, needed_rows - curr_dispatch_rows)

    if extra_rows > 0:
        insert_at = last_disp_row + 1  # Normally Row 37
        footer_merges = [
            (m.min_row, m.min_col, m.max_row, m.max_col)
            for m in list(ws_inv.merged_cells.ranges)
            if m.min_row >= insert_at
        ]
        for min_r, min_c, max_r, max_c in footer_merges:
            ws_inv.unmerge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

        ws_inv.insert_rows(insert_at, amount=extra_rows)

        src_height = ws_inv.row_dimensions[last_disp_row].height
        for new_r in range(insert_at, insert_at + extra_rows):
            if src_height:
                ws_inv.row_dimensions[new_r].height = src_height
            for c in range(1, 16):
                src_cell = ws_inv.cell(row=last_disp_row, column=c)
                dst_cell = ws_inv.cell(row=new_r, column=c)
                if src_cell.has_style:
                    dst_cell.font = copy(src_cell.font)
                    dst_cell.border = copy(src_cell.border)
                    dst_cell.fill = copy(src_cell.fill)
                    dst_cell.alignment = copy(src_cell.alignment)
                    dst_cell.number_format = src_cell.number_format

        for min_r, min_c, max_r, max_c in footer_merges:
            ws_inv.merge_cells(
                start_row=min_r + extra_rows,
                start_column=min_c,
                end_row=max_r + extra_rows,
                end_column=max_c,
            )

    num_dispatch_rows = curr_dispatch_rows + extra_rows
    f_row = curr_footer_row + extra_rows

    # Update Print Area so expanded invoice prints cleanly
    ws_inv.print_area = f"A1:O{f_row + 10}"

    # Input Cell L7 (Invoice No.)
    ws_inv["L7"] = first_inv_no
    ws_inv["L7"].fill = yellow_fill
    ws_inv["L7"].font = Font(name="Calibri", size=12, bold=True, color="000000")

    # Party Details (A7, A8, A10)
    ws_inv["A7"] = f'=IFERROR(INDEX(Sales_Data!$C$2:$C${R},MATCH($L$7,Sales_Data!$A$2:$A${R},0)),"")'
    ws_inv["A8"] = '=IF($A$7="","",IFERROR(INDEX(Party_Master!$B$2:$B$1000,MATCH($A$7,Party_Master!$A$2:$A$1000,0)),""))'
    ws_inv["A10"] = (
        '=IF($A$7="","","GSTIN / PAN: "&'
        'IFERROR(INDEX(Party_Master!$D$2:$D$1000,MATCH($A$7,Party_Master!$A$2:$A$1000,0)),"")&'
        '"  |  State: "&IFERROR(INDEX(Party_Master!$E$2:$E$1000,MATCH($A$7,Party_Master!$A$2:$A$1000,0)),"")&'
        '" ("&IFERROR(INDEX(Party_Master!$F$2:$F$1000,MATCH($A$7,Party_Master!$A$2:$A$1000,0)),"")&")")'
    )

    # Invoice Date (L8), Total Trips (L9), Billing Period (L10)
    ws_inv["L8"] = f'=IFERROR(INDEX(Sales_Data!$B$2:$B${R},MATCH($L$7,Sales_Data!$A$2:$A${R},0)),"")'
    ws_inv["L8"].number_format = "dd/mm/yyyy"
    ws_inv["L9"] = f'=IF($L$7="","",COUNTIF(Sales_Data!$A$2:$A${R},$L$7)&" Trips (Listed Below)")'
    ws_inv["L10"] = (
        f'=IF($L$7="","",IFERROR('
        f'TEXT(INDEX(Sales_Data!$D$2:$D${R},MATCH(1,Sales_Data!$N$2:$N${R},0)),"dd-mmm-yyyy")&" to "&'
        f'TEXT(INDEX(Sales_Data!$D$2:$D${R},MATCH(COUNTIF(Sales_Data!$A$2:$A${R},$L$7),Sales_Data!$N$2:$N${R},0)),"dd-mmm-yyyy"),""))'
    )

    # Consolidated Material Summary (Rows 13 to 21)
    for k in range(1, 10):
        r = 12 + k
        ws_inv[f"A{r}"] = f'=IFERROR(IF(MATCH({k},Sales_Data!$P$2:$P${R},0)>0,{k},""),"")'
        ws_inv[f"B{r}"] = (
            f'=IF(A{r}="","",INDEX(Sales_Data!$G$2:$G${R},MATCH(A{r},Sales_Data!$P$2:$P${R},0))&" ("&'
            f'COUNTIFS(Sales_Data!$A$2:$A${R},$L$7,Sales_Data!$G$2:$G${R},INDEX(Sales_Data!$G$2:$G${R},MATCH(A{r},Sales_Data!$P$2:$P${R},0)),Sales_Data!$J$2:$J${R},M{r})&" Trips)")'
        )
        ws_inv[f"I{r}"] = f'=IF(A{r}="","",INDEX(Sales_Data!$H$2:$H${R},MATCH(A{r},Sales_Data!$P$2:$P${R},0)))'
        ws_inv[f"K{r}"] = (
            f'=IF(A{r}="","",SUMIFS(Sales_Data!$I$2:$I${R},Sales_Data!$A$2:$A${R},$L$7,'
            f'Sales_Data!$G$2:$G${R},INDEX(Sales_Data!$G$2:$G${R},MATCH(A{r},Sales_Data!$P$2:$P${R},0)),Sales_Data!$J$2:$J${R},M{r}))'
        )
        ws_inv[f"K{r}"].number_format = "#,##0.00"
        ws_inv[f"M{r}"] = f'=IF(A{r}="","",INDEX(Sales_Data!$J$2:$J${R},MATCH(A{r},Sales_Data!$P$2:$P${R},0)))'
        ws_inv[f"M{r}"].number_format = "#,##0.00"
        ws_inv[f"N{r}"] = f'=IF(A{r}="","",ROUND(K{r}*M{r},2))'
        ws_inv[f"N{r}"].number_format = "#,##0.00"

    # Row 22: Consolidated Totals
    ws_inv["A22"] = f'="Total Consolidated Quantity ("&COUNTIF(Sales_Data!$A$2:$A${R},$L$7)&" Trips)"'
    ws_inv["K22"] = "=SUM(K13:K21)"
    ws_inv["N22"] = "=SUM(N13:N21)"

    # Dynamic Trip-Wise Dispatch Details (Left: 1..N, Right: N+1..2N)
    for offset in range(num_dispatch_rows):
        row = 26 + offset
        t_left = offset + 1
        ws_inv[f"A{row}"] = f'=IF({t_left}<=COUNTIF(Sales_Data!$A$2:$A${R},$L$7),{t_left},"")'
        ws_inv[f"B{row}"] = f'=IF(A{row}="","",INDEX(Sales_Data!$D$2:$D${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"B{row}"].number_format = "dd-mmm-yy"
        ws_inv[f"C{row}"] = f'=IF(A{row}="","",IF(INDEX(Sales_Data!$E$2:$E${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0))="","",INDEX(Sales_Data!$E$2:$E${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0))))'
        ws_inv[f"D{row}"] = f'=IF(A{row}="","",INDEX(Sales_Data!$F$2:$F${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"E{row}"] = f'=IF(A{row}="","",INDEX(Sales_Data!$G$2:$G${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"F{row}"] = f'=IF(A{row}="","",INDEX(Sales_Data!$I$2:$I${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"F{row}"].number_format = "#,##0.00"
        ws_inv[f"G{row}"] = f'=IF(A{row}="","",IF(INDEX(Sales_Data!$K$2:$K${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0))="","",INDEX(Sales_Data!$K$2:$K${R},MATCH(A{row},Sales_Data!$N$2:$N${R},0))))'

        t_right = offset + 1 + num_dispatch_rows
        ws_inv[f"I{row}"] = f'=IF({t_right}<=COUNTIF(Sales_Data!$A$2:$A${R},$L$7),{t_right},"")'
        ws_inv[f"J{row}"] = f'=IF(I{row}="","",INDEX(Sales_Data!$D$2:$D${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"J{row}"].number_format = "dd-mmm-yy"
        ws_inv[f"K{row}"] = f'=IF(I{row}="","",IF(INDEX(Sales_Data!$E$2:$E${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0))="","",INDEX(Sales_Data!$E$2:$E${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0))))'
        ws_inv[f"L{row}"] = f'=IF(I{row}="","",INDEX(Sales_Data!$F$2:$F${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"M{row}"] = f'=IF(I{row}="","",INDEX(Sales_Data!$G$2:$G${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"N{row}"] = f'=IF(I{row}="","",INDEX(Sales_Data!$I$2:$I${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0)))'
        ws_inv[f"N{row}"].number_format = "#,##0.00"
        ws_inv[f"O{row}"] = f'=IF(I{row}="","",IF(INDEX(Sales_Data!$K$2:$K${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0))="","",INDEX(Sales_Data!$K$2:$K${R},MATCH(I{row},Sales_Data!$N$2:$N${R},0))))'

    # Auto GST & Grand Total at shifted footer rows
    state_lookup = 'LOWER(TRIM(IFERROR(INDEX(Party_Master!$E$2:$E$1000,MATCH($A$7,Party_Master!$A$2:$A$1000,0)),"Maharashtra")))'
    ws_inv[f"M{f_row}"] = "=N22"
    ws_inv[f"I{f_row+1}"] = f'=IF({state_lookup}="maharashtra","Add: CGST @ 2.5%","Add: IGST @ 5%")'
    ws_inv[f"M{f_row+1}"] = f'=IF({state_lookup}="maharashtra",ROUND(M{f_row}*0.025,2),ROUND(M{f_row}*0.05,2))'
    ws_inv[f"I{f_row+2}"] = f'=IF({state_lookup}="maharashtra","Add: SGST @ 2.5%","")'
    ws_inv[f"M{f_row+2}"] = f'=IF({state_lookup}="maharashtra",ROUND(M{f_row}*0.025,2),0)'
    ws_inv[f"M{f_row+3}"] = f"=ROUND(SUM(M{f_row}:M{f_row+2}),0)-SUM(M{f_row}:M{f_row+2})"
    ws_inv[f"M{f_row+4}"] = f"=ROUND(SUM(M{f_row}:M{f_row+2}),0)"
    ws_inv[f"A{f_row+1}"] = ""


def write_sales_and_party_to_workbook(
    sales_df: pd.DataFrame,
    party_df: pd.DataFrame,
    missing_df: pd.DataFrame,
    template_bytes: Optional[bytes],
) -> bytes:
    if template_bytes:
        wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    else:
        wb = openpyxl.Workbook()
        ws_default = wb.active
        ws_default.title = "Sales_Data"
        wb.create_sheet("Party_Master")

    has_single_page = "Single-Page Tax Invoice" in wb.sheetnames
    has_two_formats = ("Format_1_Consolidated" in wb.sheetnames) and ("Format_2_Detailed" in wb.sheetnames)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- 1. Populate Sales_Data (10,000 Rows + Calculated Table Columns for Auto-Fill on Insert) ---
    ws_s = wb["Sales_Data"] if "Sales_Data" in wb.sheetnames else wb.create_sheet("Sales_Data")
    ws_s._tables.clear()
    if ws_s.max_row > 0:
        ws_s.delete_rows(1, ws_s.max_row)

    if has_single_page:
        full_sales_headers = SALES_COLUMNS + ["Helper: Trip Seq", "Helper: Prod+Rate Key", "Helper: Unique Seq"]
    elif has_two_formats:
        full_sales_headers = SALES_COLUMNS + [
            "Helper: F1 Trip Seq", "Helper: Prod+Rate Key", "Helper: F1 Unique Seq", "Helper: F2 Trip Seq"
        ]
    else:
        full_sales_headers = SALES_COLUMNS

    for c_idx, h in enumerate(full_sales_headers, start=1):
        cell = ws_s.cell(row=1, column=c_idx, value=h)
        cell.fill, cell.font = header_fill, header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_s.freeze_panes = "A2"

    total_rows_target = max(len(sales_df) + 1000, 10000)
    last_data_row = total_rows_target + 1
    R_REF = last_data_row + 5

    # Write extracted PDF rows
    for idx, row in sales_df.iterrows():
        r = idx + 2
        inv_val = clean_invoice_no_val(row["Invoice No."])
        inv_dt = parse_date_obj(row["Invoice Date"])
        disp_dt = parse_date_obj(row["Dispatch Date"])

        ws_s.cell(row=r, column=1, value=inv_val)
        c_inv_dt = ws_s.cell(row=r, column=2, value=inv_dt if inv_dt else row["Invoice Date"])
        c_inv_dt.number_format = "dd-mmm-yyyy"
        ws_s.cell(row=r, column=3, value=row["Party Name"])
        c_disp_dt = ws_s.cell(row=r, column=4, value=disp_dt if disp_dt else row["Dispatch Date"])
        c_disp_dt.number_format = "dd-mmm-yyyy"
        ws_s.cell(row=r, column=5, value=clean_challan_val(row["Challan No."]))
        ws_s.cell(row=r, column=6, value=row["Vehicle No."])
        ws_s.cell(row=r, column=7, value=row["Material / Metal"])
        ws_s.cell(row=r, column=8, value=str(row["HSN Code"]) if pd.notna(row["HSN Code"]) else "")
        c_qty = ws_s.cell(row=r, column=9, value=float(row["Qty (Ton)"]))
        c_qty.number_format = "#,##0.00"
        c_rate = ws_s.cell(row=r, column=10, value=float(row["Rate (₹/Ton)"]))
        c_rate.number_format = "#,##0.00"
        royalty = row["Royalty Brass"]
        ws_s.cell(row=r, column=11, value=None if pd.isna(royalty) or royalty == "" else royalty)
        ws_s.cell(row=r, column=13, value=None if pd.isna(row["Remarks"]) or row["Remarks"] == "" else row["Remarks"])

    # Fill live insert-safe formulas for ALL rows from Row 2 to Row 10001
    for r in range(2, last_data_row + 1):
        c_amt = ws_s.cell(row=r, column=12, value=f'=IF(I{r}="","",ROUND(I{r}*J{r},2))')
        c_amt.number_format = "#,##0.00"

        if has_single_page:
            ws_s.cell(row=r, column=14, value=f'=IF(AND(A{r}<>"",A{r}=\'Single-Page Tax Invoice\'!$L$7),COUNTIF($A$2:A{r},\'Single-Page Tax Invoice\'!$L$7),"")')
            ws_s.cell(row=r, column=15, value=f'=IF(A{r}="","",A{r}&"|"&G{r}&"|"&TEXT(J{r},"0.00"))')
            ws_s.cell(row=r, column=16, value=f'=IF(AND(A{r}<>"",A{r}=\'Single-Page Tax Invoice\'!$L$7,COUNTIF($O$2:O{r},O{r})=1),MAX($P$1:INDEX($P$1:$P${R_REF},ROW()-1))+1,"")')
        elif has_two_formats:
            ws_s.cell(row=r, column=14, value=f'=IF(AND(A{r}<>"",A{r}=\'Format_1_Consolidated\'!$L$6),COUNTIF($A$2:A{r},\'Format_1_Consolidated\'!$L$6),"")')
            ws_s.cell(row=r, column=15, value=f'=IF(A{r}="","",A{r}&"|"&G{r}&"|"&TEXT(J{r},"0.00"))')
            ws_s.cell(row=r, column=16, value=f'=IF(AND(A{r}<>"",A{r}=\'Format_1_Consolidated\'!$L$6,COUNTIF($O$2:O{r},O{r})=1),MAX($P$1:INDEX($P$1:$P${R_REF},ROW()-1))+1,"")')
            ws_s.cell(row=r, column=17, value=f'=IF(AND(A{r}<>"",A{r}=\'Format_2_Detailed\'!$F$6),COUNTIF($A$2:A{r},\'Format_2_Detailed\'!$F$6),"")')

    # Define Calculated Column Formulas in Table XML so Excel 100% auto-fills on Row Insert!
    calc_formulas: Dict[int, str] = {
        12: 'IF(I2="","",ROUND(I2*J2,2))',
    }
    if has_single_page:
        calc_formulas[14] = 'IF(AND(A2<>"",A2=\'Single-Page Tax Invoice\'!$L$7),COUNTIF($A$2:A2,\'Single-Page Tax Invoice\'!$L$7),"")'
        calc_formulas[15] = 'IF(A2="","",A2&"|"&G2&"|"&TEXT(J2,"0.00"))'
        calc_formulas[16] = f'IF(AND(A2<>"",A2=\'Single-Page Tax Invoice\'!$L$7,COUNTIF($O$2:O2,O2)=1),MAX($P$1:INDEX($P$1:$P${R_REF},ROW()-1))+1,"")'
    elif has_two_formats:
        calc_formulas[14] = 'IF(AND(A2<>"",A2=\'Format_1_Consolidated\'!$L$6),COUNTIF($A$2:A2,\'Format_1_Consolidated\'!$L$6),"")'
        calc_formulas[15] = 'IF(A2="","",A2&"|"&G2&"|"&TEXT(J2,"0.00"))'
        calc_formulas[16] = f'IF(AND(A2<>"",A2=\'Format_1_Consolidated\'!$L$6,COUNTIF($O$2:O2,O2)=1),MAX($P$1:INDEX($P$1:$P${R_REF},ROW()-1))+1,"")'
        calc_formulas[17] = 'IF(AND(A2<>"",A2=\'Format_2_Detailed\'!$F$6),COUNTIF($A$2:A2,\'Format_2_Detailed\'!$F$6),"")'

    last_col_letter = get_column_letter(len(full_sales_headers))
    tab = Table(displayName="SalesDataTable", ref=f"A1:{last_col_letter}{last_data_row}")
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight9", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    tab.tableColumns = [
        TableColumn(
            id=i,
            name=h,
            calculatedColumnFormula=TableFormula(attr_text=calc_formulas[i]) if i in calc_formulas else None,
        )
        for i, h in enumerate(full_sales_headers, start=1)
    ]
    ws_s.add_table(tab)

    s_widths = [12, 14, 34, 14, 12, 16, 16, 10, 12, 13, 13, 18, 16, 16, 22, 16, 16]
    for i, w in enumerate(s_widths[: len(full_sales_headers)], start=1):
        ws_s.column_dimensions[get_column_letter(i)].width = w

    # --- 2. Populate Party_Master ---
    ws_p = wb["Party_Master"] if "Party_Master" in wb.sheetnames else wb.create_sheet("Party_Master")
    if ws_p.max_row > 0:
        ws_p.delete_rows(1, ws_p.max_row)
    for c_idx, h in enumerate(PARTY_COLUMNS, start=1):
        cell = ws_p.cell(row=1, column=c_idx, value=h)
        cell.fill, cell.font = header_fill, header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_p.freeze_panes = "A2"

    for idx, row in party_df.iterrows():
        r = idx + 2
        for c_idx, col_name in enumerate(PARTY_COLUMNS, start=1):
            val = row[col_name]
            ws_p.cell(row=r, column=c_idx, value=None if pd.isna(val) else val)
            ws_p.cell(row=r, column=c_idx).border = border

    p_widths = [34, 48, 48, 20, 16, 12]
    for i, w in enumerate(p_widths, start=1):
        ws_p.column_dimensions[get_column_letter(i)].width = w

    # --- 3. Automate 'Single-Page Tax Invoice' (Auto-Expands beyond 22 trips!) ---
    if has_single_page and not sales_df.empty:
        first_inv = clean_invoice_no_val(sales_df.iloc[0]["Invoice No."])
        max_trips = int(sales_df.groupby("Invoice No.").size().max())
        automate_single_page_tax_invoice(wb["Single-Page Tax Invoice"], first_inv, R_REF, max_trips)

    # --- 4. Populate Missing_Invoices ---
    if not missing_df.empty:
        ws_m = wb["Missing_Invoices"] if "Missing_Invoices" in wb.sheetnames else wb.create_sheet("Missing_Invoices")
        if ws_m.max_row > 0:
            ws_m.delete_rows(1, ws_m.max_row)
        for c_idx, h in enumerate(MISSING_COLUMNS, start=1):
            cell = ws_m.cell(row=1, column=c_idx, value=h)
            cell.fill, cell.font = header_fill, header_font
        for idx, row in missing_df.iterrows():
            r = idx + 2
            for c_idx, col_name in enumerate(MISSING_COLUMNS, start=1):
                ws_m.cell(row=r, column=c_idx, value=row[col_name])

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ==========================================
# SESSION STATE
# ==========================================
if "sales_df" not in st.session_state:
    st.session_state.sales_df = pd.DataFrame(columns=SALES_COLUMNS)
if "party_df" not in st.session_state:
    st.session_state.party_df = pd.DataFrame(columns=PARTY_COLUMNS)
if "skipped_df" not in st.session_state:
    st.session_state.skipped_df = pd.DataFrame(columns=MISSING_COLUMNS)
if "template_bytes" not in st.session_state:
    if os.path.exists(DEFAULT_TEMPLATE_FILE):
        with open(DEFAULT_TEMPLATE_FILE, "rb") as f:
            st.session_state.template_bytes = f.read()
        st.session_state.template_name = DEFAULT_TEMPLATE_FILE
    else:
        st.session_state.template_bytes = None
        st.session_state.template_name = ""

# ==========================================
# SIDEBAR: TEMPLATE UPLOAD
# ==========================================
with st.sidebar:
    st.header("1️⃣ Invoice Template")
    with st.form("load_template_form", clear_on_submit=True):
        tpl_file = st.file_uploader("Upload Excel Template (.xlsx)", type=["xlsx"])
        load_existing_rows = st.checkbox("Template me purana data bhi saath rakhein", value=False)
        tpl_clicked = st.form_submit_button("📥 Load Template", use_container_width=True)

    if tpl_clicked and tpl_file is not None:
        try:
            raw_tpl = tpl_file.getvalue()
            st.session_state.template_bytes = raw_tpl
            st.session_state.template_name = tpl_file.name
            if load_existing_rows:
                xls = pd.ExcelFile(io.BytesIO(raw_tpl))
                if "Sales_Data" in xls.sheet_names:
                    s_df = pd.read_excel(xls, sheet_name="Sales_Data")
                    for c in SALES_COLUMNS:
                        if c not in s_df.columns:
                            s_df[c] = None
                    s_df = s_df[s_df["Invoice No."].notna()][SALES_COLUMNS]
                    st.session_state.sales_df = s_df.reset_index(drop=True)
                if "Party_Master" in xls.sheet_names:
                    p_df = pd.read_excel(xls, sheet_name="Party_Master")
                    for c in PARTY_COLUMNS:
                        if c not in p_df.columns:
                            p_df[c] = None
                    p_df = p_df[p_df["Party Name"].notna()][PARTY_COLUMNS]
                    st.session_state.party_df = p_df.reset_index(drop=True)
            st.success(f"✅ Template `{tpl_file.name}` load ho gaya!")
        except Exception as e:
            st.error(f"Error: {e}")

    if st.session_state.template_bytes is not None:
        st.info(f"📄 Active Template: `{st.session_state.template_name}`")

    st.divider()
    overwrite_duplicates = st.checkbox("Duplicate Invoice No. overwrite karein", value=False)
    if st.button("🗑️ Clear Current Session Data", use_container_width=True):
        st.session_state.sales_df = pd.DataFrame(columns=SALES_COLUMNS)
        st.session_state.party_df = pd.DataFrame(columns=PARTY_COLUMNS)
        st.session_state.skipped_df = pd.DataFrame(columns=MISSING_COLUMNS)
        st.rerun()

# ==========================================
# MAIN AREA: UPLOAD PDFs
# ==========================================
st.subheader("2️⃣ Invoices PDF Upload Karein")
upload_tab1, upload_tab2 = st.tabs(["🚀 Google Drive Link (Fastest)", "📁 Direct Upload (1–15 files)"])

with upload_tab1:
    with st.form("gdrive_form", clear_on_submit=True):
        gdrive_url = st.text_input("Google Drive ZIP / PDF Link paste karein", placeholder="https://drive.google.com/file/d/xxxxxxxxxxxx/view?usp=sharing")
        gdrive_clicked = st.form_submit_button("⚡ Fetch from Google Drive & Extract", type="primary", use_container_width=True)
    if gdrive_clicked:
        if not gdrive_url.strip():
            st.error("Kripya Google Drive ka link paste karein.")
        else:
            try:
                with st.spinner("Google Drive se file fetch ho rahi hai..."):
                    pdf_items = download_from_gdrive(gdrive_url)
                process_pdf_batch(pdf_items, overwrite_duplicates)
            except Exception as e:
                st.error(f"❌ Error: {e}")

with upload_tab2:
    with st.form("direct_upload_form", clear_on_submit=True):
        uploaded_files = st.file_uploader("1 ZIP file ya kam PDFs select karein", type=["zip", "pdf"], accept_multiple_files=True)
        direct_clicked = st.form_submit_button("⚡ Extract & Update Data", type="primary", use_container_width=True)
    if direct_clicked and uploaded_files:
        with st.spinner("Files unpack ho rahi hain..."):
            pdf_items = extract_pdfs_from_uploads(uploaded_files)
        process_pdf_batch(pdf_items, overwrite_duplicates)

# ==========================================
# PREVIEW & DOWNLOAD
# ==========================================
if not st.session_state.sales_df.empty:
    st.divider()
    missing_df = find_missing_invoices(st.session_state.sales_df, st.session_state.skipped_df)
    if not missing_df.empty:
        miss_list = missing_df["Missing / Expected Bill No"].dropna().astype(str).unique().tolist()
        st.warning(f"⚠️ **Missing / Mismatch Invoices:** {', '.join(miss_list)}")
    else:
        st.success("✅ Koi bhi invoice number sequence me missing nahi hai!")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Invoices", st.session_state.sales_df["Invoice No."].nunique())
    col2.metric("Total Trips", len(st.session_state.sales_df))
    col3.metric("Total Parties", len(st.session_state.party_df))
    col4.metric("Total Taxable (₹)", f"₹ {st.session_state.sales_df['Taxable Amount (₹)'].sum():,.2f}")

    tab1, tab2, tab3 = st.tabs(["📊 Sales_Data", "🏢 Party_Master", "⚠️ Missing Invoices"])
    with tab1:
        st.dataframe(st.session_state.sales_df, use_container_width=True, hide_index=True)
    with tab2:
        st.dataframe(st.session_state.party_df, use_container_width=True, hide_index=True)
    with tab3:
        st.dataframe(missing_df, use_container_width=True, hide_index=True) if not missing_df.empty else st.write("No missing invoices found.")

    excel_bytes = write_sales_and_party_to_workbook(
        st.session_state.sales_df,
        st.session_state.party_df,
        missing_df,
        st.session_state.template_bytes,
    )
    st.download_button(
        label="⬇️ Download Automated Tax Invoice Excel (.xlsx)",
        data=excel_bytes,
        file_name=f"Saikrupa_Automated_Invoice_{datetime.now().strftime('%d%m%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
