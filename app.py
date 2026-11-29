import io
import os
import re
import tempfile
import zipfile
from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import gdown
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from pypdf import PdfReader
import streamlit as st

st.set_page_config(page_title="Invoice PDF to Excel Extractor (Turbo)", page_icon="⚡", layout="wide")
st.title("⚡ Building Material Invoice PDF to Excel Extractor")
st.caption("Accurate Metal-Wise TON & Total • Clear Invoice Separation • PDF Auto-Check • Google Drive Fast Import")

DATE_PAT = r"(?:\d{1,2}[-/\.](?:[A-Za-z]{3,9}|\d{1,2})[-/\.]\d{2,4})"
NUM_PAT = r"\d+(?:,\d+)*(?:\.\d+)?"

MASTER_COLUMNS = [
    "Financial Year", "Bill No", "Invoice Date", "Bill To Name", "Bill To Address",
    "Shipping Address", "Customer GST/PAN", "Customer State", "HSN Code", "Trips",
    "Metal Type", "TON", "Rate", "Amount (TON x Rate)", "CGST (2.5%)", "SGST (2.5%)",
    "IGST (5%)", "Line Total", "Invoice Round Off", "Invoice Grand Total",
    "PDF Printed Total", "Check Status", "Remark (Disp Date - Ch No - Veh No)", "Source File",
]

MISSING_COLUMNS = [
    "Missing / Expected Bill No", "Status", "PDF Printed Bill No",
    "Financial Year", "Invoice Date", "Bill To Name", "Bill To Address",
    "Shipping Address", "Customer GST/PAN", "Customer State", "HSN Code", "Trips",
    "Metal Type", "TON", "Rate", "Amount (TON x Rate)", "CGST (2.5%)", "SGST (2.5%)",
    "IGST (5%)", "Line Total", "Invoice Round Off", "Invoice Grand Total",
    "PDF Printed Total", "Check Status", "Remark (Disp Date - Ch No - Veh No)", "Source File",
]


def parse_date_ddmmyyyy(raw: str) -> str:
    if not raw:
        return ""
    s = raw.strip().replace(".", "-").replace("/", "-")
    for fmt in ("%d-%m-%Y", "%d-%m-%y", "%d-%b-%y", "%d-%b-%Y", "%d-%B-%y", "%d-%B-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return raw.strip()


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
    return m


def to_float(val: str) -> float:
    return float(str(val).replace(",", "").strip())


def extract_bill_number_int(bill_no: str) -> Optional[int]:
    digits = re.findall(r"\d+", str(bill_no))
    return int(digits[-1]) if digits else None


def extract_filename_bill_int(filename: str) -> Optional[int]:
    m = re.match(r"^\s*(\d+)", str(filename).strip())
    return int(m.group(1)) if m else None


def get_financial_year(date_str: str) -> str:
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d-%b-%y", "%d-%b-%Y", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(str(date_str).strip(), fmt)
            return f"{dt.year}-{str(dt.year + 1)[-2:]}" if dt.month >= 4 else f"{dt.year - 1}-{str(dt.year)[-2:]}"
        except ValueError:
            continue
    return ""


def extract_pdf_printed_total(p1_lines: List[str]) -> Optional[float]:
    for line in p1_lines:
        m = re.search(rf"(?<!Gross\s)\bTotal\b\s*[:\-]?\s*({NUM_PAT})", line, re.IGNORECASE)
        if m:
            return to_float(m.group(1))
    return None


def parse_pdf_invoice(pdf_bytes: bytes, source_filename: str) -> List[dict]:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    if not reader.pages:
        raise ValueError("PDF me koi page nahi mila.")

    p1_text = reader.pages[0].extract_text(extraction_mode="layout") or ""
    if not p1_text.strip():
        raise ValueError("Is PDF me readable text nahi hai (scanned image PDF ho sakta hai).")

    p1_lines = p1_text.splitlines()
    pdf_printed_total = extract_pdf_printed_total(p1_lines)

    # 1. Bill No & Invoice Date
    bill_no, invoice_date, bill_no_idx = "", "", None
    for idx, line in enumerate(p1_lines):
        if not bill_no:
            m_bill = re.search(r"Bill\s*No\.?\s*[:\-]?\s*([A-Za-z0-9/\-]+)", line, re.IGNORECASE)
            if m_bill:
                bill_no, bill_no_idx = m_bill.group(1).strip(), idx
        if not invoice_date:
            m_date = re.search(r"Date\s*[:\-]?\s*(" + DATE_PAT + r")", line, re.IGNORECASE)
            if m_date:
                invoice_date = parse_date_ddmmyyyy(m_date.group(1))
    if not bill_no:
        m_fn = re.match(r"^\s*(\d+)", source_filename)
        if m_fn:
            bill_no = m_fn.group(1)

    # 2. Bill To & Shipping Address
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

    bill_to_name = bill_to_lines[0] if bill_to_lines else ""
    bill_to_address = ", ".join(bill_to_lines[1:]) if len(bill_to_lines) > 1 else ""
    shipping_address = ", ".join(shipping_lines)

    # 3. Customer GST/PAN & State
    customer_gst_pan, customer_state = "", ""
    if gst_idx is not None:
        gst_line = p1_lines[gst_idx]
        m_gstin = re.search(r"\b(\d{2}[A-Z]{5}\d{4}[A-Z][0-9A-Z]{1,3})\b", gst_line)
        m_pan = re.search(r"\b([A-Z]{5}\d{4}[A-Z])\b", gst_line)
        parts = re.split(r"\s{3,}", gst_line.strip())
        if m_gstin:
            customer_gst_pan = m_gstin.group(1).strip()
        elif m_pan:
            customer_gst_pan = m_pan.group(1).strip()
        elif parts:
            left_gst = re.sub(r"^GST\s*NO\.?\s*/?\s*PAN\s*NO\.?\s*[:\-]*\s*", "", parts[0], flags=re.IGNORECASE).strip()
            customer_gst_pan = re.sub(r"^(?:GST|PAN)\s*No\.?\s*[:\-]*\s*", "", left_gst, flags=re.IGNORECASE).strip()
        if len(parts) >= 2 and parts[-1].strip() != customer_gst_pan:
            customer_state = normalize_state(parts[-1].strip())
    if not customer_state and customer_gst_pan.startswith("27"):
        customer_state = "Maharashtra"

    # 4. HSN Code
    hsn_code = ""
    for line in p1_lines:
        m_hsn = re.search(r"HSN\s*CODE\.?\s*[:\-]?\s*([0-9]+)", line, re.IGNORECASE)
        if m_hsn:
            hsn_code = m_hsn.group(1).strip()
            break

    # 5. Extract Page 1 Table Rows (Column-Safe Split so NO row is skipped!)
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

            left_str, ton_s, rate_s, amt_s = m_tail.groups()
            cols = [c.strip() for c in re.split(r"\s{2,}", left_str.strip()) if c.strip()]
            if not cols:
                continue

            # Last column before TON/Rate/Amount is ALWAYS Metal Type
            metal_norm = normalize_metal(cols[-1])
            other_cols = cols[:-1]
            ton_val, rate_val, amt_val = to_float(ton_s), to_float(rate_s), to_float(amt_s)
            summary_rates[metal_norm] = rate_val

            d_date = ""
            rem_tokens = []
            for tok in other_cols:
                m_dt = re.search(DATE_PAT, tok)
                if m_dt and not d_date:
                    d_date = parse_date_ddmmyyyy(m_dt.group(0))
                    rest = (tok[:m_dt.start()] + " " + tok[m_dt.end():]).strip()
                    if rest:
                        rem_tokens.append(rest)
                else:
                    rem_tokens.append(tok)

            if d_date or (len(rem_tokens) >= 1 and not (len(rem_tokens) == 1 and rem_tokens[0].isdigit())):
                challan_no, veh_no = "", ""
                for tok in rem_tokens:
                    if re.search(r"[A-Za-z]", tok) and not veh_no:
                        veh_no = re.sub(r"\s+", " ", tok.upper())
                    elif not challan_no:
                        challan_no = tok
                    elif not veh_no:
                        veh_no = tok
                p1_dispatch_rows.append({
                    "dispatch_date": d_date, "challan_no": challan_no, "vehicle_no": veh_no,
                    "metal_type": metal_norm, "ton": ton_val, "rate": rate_val, "amount": amt_val,
                })
            else:
                p1_summary_rows.append({
                    "dispatch_date": invoice_date, "challan_no": "", "vehicle_no": "",
                    "metal_type": metal_norm, "ton": ton_val, "rate": rate_val, "amount": amt_val,
                })

    # 6. Extract Page 2+ Challan / Dispatch Table (Column-Safe Split)
    p2_dispatch_rows: List[dict] = []
    for page in reader.pages[1:]:
        p_text = page.extract_text(extraction_mode="layout") or ""
        for line in p_text.splitlines():
            s = line.strip()
            if not s or re.search(r"Sr\.?\s*No|VEHIC|TOTAL", s, re.IGNORECASE):
                continue

            m_dt = re.search(DATE_PAT, s)
            m_ton_end = re.search(rf"\s+({NUM_PAT})$", s)
            if not m_dt or not m_ton_end:
                continue

            d_date = parse_date_ddmmyyyy(m_dt.group(0))
            ton_val = to_float(m_ton_end.group(1))
            mid = s[m_dt.end() : m_ton_end.start()].strip()
            mid_cols = [c.strip() for c in re.split(r"\s{2,}", mid) if c.strip()]
            if not mid_cols:
                continue

            metal_norm = normalize_metal(mid_cols[-1])
            rem = mid_cols[:-1]
            challan_no, veh_no = "", ""
            for tok in rem:
                if re.search(r"[A-Za-z]", tok) and not veh_no:
                    veh_no = re.sub(r"\s+", " ", tok.upper())
                elif not challan_no:
                    challan_no = tok
                elif not veh_no:
                    veh_no = tok

            if metal_norm:
                p2_dispatch_rows.append({
                    "dispatch_date": d_date, "challan_no": challan_no, "vehicle_no": veh_no,
                    "metal_type": metal_norm, "ton": ton_val, "rate": summary_rates.get(metal_norm, 0.0),
                })

    # 7. Group by (Metal Type, Rate) -> Exact Billing Totals
    grouped = OrderedDict()
    if p1_summary_rows and not p1_dispatch_rows:
        # 2-Page Invoice: Page 1 Summary has exact billed TON, Rate, Amount
        for s_item in p1_summary_rows:
            key = (s_item["metal_type"], float(s_item["rate"]))
            if key not in grouped:
                grouped[key] = {"metal_type": s_item["metal_type"], "rate": float(s_item["rate"]), "ton": 0.0, "trips": 0, "remarks": []}
            grouped[key]["ton"] += float(s_item["ton"])

        if p2_dispatch_rows:
            for d_item in p2_dispatch_rows:
                matched_key = next((k for k in grouped.keys() if k[0] == d_item["metal_type"]), None)
                if matched_key is not None:
                    grouped[matched_key]["trips"] += 1
                    parts = [str(p).strip() for p in (d_item["dispatch_date"], d_item["challan_no"], d_item["vehicle_no"]) if str(p).strip()]
                    if parts:
                        grouped[matched_key]["remarks"].append(" - ".join(parts))
        else:
            for k in grouped:
                grouped[k]["trips"] = 1
    else:
        # 1-Page Invoice: Sum exact vehicle-wise TON per Metal Type
        for item in (p1_dispatch_rows or p2_dispatch_rows):
            key = (item["metal_type"], float(item["rate"]))
            if key not in grouped:
                grouped[key] = {"metal_type": item["metal_type"], "rate": float(item["rate"]), "ton": 0.0, "trips": 0, "remarks": []}
            grouped[key]["ton"] += float(item["ton"])
            grouped[key]["trips"] += 1
            parts = [str(p).strip() for p in (item["dispatch_date"], item["challan_no"], item["vehicle_no"]) if str(p).strip()]
            if parts:
                grouped[key]["remarks"].append(" - ".join(parts))

    # 8. Calculate Invoice Totals & Compare with PDF Printed Total
    is_maharashtra = customer_state.lower() == "maharashtra"
    fy = get_financial_year(invoice_date)
    bill_no_clean = str(bill_no).strip()

    inv_gross = round(sum(round(round(g["ton"], 2) * round(g["rate"], 2), 2) for g in grouped.values()), 2)
    if is_maharashtra:
        inv_cgst = round(inv_gross * 0.025, 2)
        inv_sgst = round(inv_gross * 0.025, 2)
        inv_igst = 0.0
    else:
        inv_cgst, inv_sgst, inv_igst = 0.0, 0.0, round(inv_gross * 0.05, 2)

    raw_total = inv_gross + inv_cgst + inv_sgst + inv_igst
    inv_grand_total = float(round(raw_total))
    inv_round_off = round(inv_grand_total - raw_total, 2)

    if pdf_printed_total is None:
        check_status = "No PDF Total Found"
    elif abs(inv_grand_total - pdf_printed_total) <= 1.0:
        check_status = "✅ Match"
    else:
        check_status = f"⚠️ Mismatch (Diff: {round(inv_grand_total - pdf_printed_total, 2)})"

    result_rows = []
    if not grouped:
        row = {c: None for c in MASTER_COLUMNS}
        row.update({
            "Financial Year": fy, "Bill No": bill_no_clean, "Invoice Date": invoice_date,
            "Bill To Name": bill_to_name, "Bill To Address": bill_to_address, "Shipping Address": shipping_address,
            "Customer GST/PAN": customer_gst_pan, "Customer State": customer_state, "HSN Code": hsn_code,
            "Trips": 0, "TON": 0.0, "Rate": 0.0, "Amount (TON x Rate)": 0.0, "CGST (2.5%)": 0.0,
            "SGST (2.5%)": 0.0, "IGST (5%)": 0.0, "Line Total": 0.0, "Invoice Round Off": 0.0,
            "Invoice Grand Total": 0.0, "PDF Printed Total": pdf_printed_total, "Check Status": check_status,
            "Remark (Disp Date - Ch No - Veh No)": "", "Source File": source_filename,
        })
        return [row]

    for idx, g in enumerate(grouped.values()):
        m_ton = round(g["ton"], 2)
        m_rate = round(g["rate"], 2)
        m_amount = round(m_ton * m_rate, 2)
        if is_maharashtra:
            cgst, sgst, igst = round(m_amount * 0.025, 2), round(m_amount * 0.025, 2), 0.0
        else:
            cgst, sgst, igst = 0.0, 0.0, round(m_amount * 0.05, 2)
        line_total = round(m_amount + cgst + sgst + igst, 2)

        result_rows.append({
            "Financial Year": fy, "Bill No": bill_no_clean, "Invoice Date": invoice_date,
            "Bill To Name": bill_to_name, "Bill To Address": bill_to_address, "Shipping Address": shipping_address,
            "Customer GST/PAN": customer_gst_pan, "Customer State": customer_state, "HSN Code": hsn_code,
            "Trips": g["trips"], "Metal Type": g["metal_type"], "TON": m_ton, "Rate": m_rate,
            "Amount (TON x Rate)": m_amount, "CGST (2.5%)": cgst, "SGST (2.5%)": sgst, "IGST (5%)": igst,
            "Line Total": line_total,
            "Invoice Round Off": inv_round_off if idx == 0 else None,
            "Invoice Grand Total": inv_grand_total if idx == 0 else None,
            "PDF Printed Total": pdf_printed_total if idx == 0 else None,
            "Check Status": check_status if idx == 0 else None,
            "Remark (Disp Date - Ch No - Veh No)": " | ".join(g["remarks"]),
            "Source File": source_filename,
        })

    return result_rows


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


def reorder_columns(df: pd.DataFrame) -> pd.DataFrame:
    existing_pref = [c for c in MASTER_COLUMNS if c in df.columns]
    remaining = [c for c in df.columns if c not in existing_pref]
    return df[existing_pref + remaining]


def load_existing_master_excel(excel_file) -> Tuple[pd.DataFrame, pd.DataFrame]:
    raw_bytes = excel_file.getvalue()
    xls = pd.ExcelFile(io.BytesIO(raw_bytes))
    if "Master_Invoice_Data" not in xls.sheet_names:
        raise ValueError("'Master_Invoice_Data' sheet nahi mili.")

    preview = pd.read_excel(io.BytesIO(raw_bytes), sheet_name="Master_Invoice_Data", header=None, nrows=10)
    header_row = 0
    for idx, row in preview.iterrows():
        if "Bill No" in [str(v).strip() for v in row.values]:
            header_row = idx
            break

    df = pd.read_excel(io.BytesIO(raw_bytes), sheet_name="Master_Invoice_Data", header=header_row)
    drop_cols = [c for c in ["Bill No (Num)", "Company Name", "Company GSTIN", "Company PAN", "Company Details"] if c in df.columns]
    if drop_cols:
        df = df.drop(columns=drop_cols)
    master_df = reorder_columns(df)

    skipped_df = pd.DataFrame(columns=MISSING_COLUMNS)
    if "Missing_Invoices" in xls.sheet_names:
        miss_df = pd.read_excel(io.BytesIO(raw_bytes), sheet_name="Missing_Invoices")
        if "Source File" in miss_df.columns:
            valid_skipped = miss_df[miss_df["Source File"].notna() & (miss_df["Source File"].astype(str).str.strip() != "")].copy()
            if not valid_skipped.empty:
                for col in MISSING_COLUMNS:
                    if col not in valid_skipped.columns:
                        valid_skipped[col] = None
                skipped_df = valid_skipped[MISSING_COLUMNS].reset_index(drop=True)
    return master_df, skipped_df


def sort_by_bill_no(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "Bill No" not in df.columns:
        return df
    sort_keys = df["Bill No"].apply(lambda x: extract_bill_number_int(x) or 0)
    return df.assign(_k=sort_keys).sort_values(by="_k", ascending=True, kind="mergesort").drop(columns=["_k"]).reset_index(drop=True)


def build_skipped_rows(fname: str, invoice_rows: List[dict]) -> List[dict]:
    printed_bill = str(invoice_rows[0]["Bill No"]).strip()
    fn_num = extract_filename_bill_int(fname)
    pr_num = extract_bill_number_int(printed_bill)
    exp_str = f"{fn_num:02d}" if fn_num is not None else printed_bill
    status_msg = (
        f"PDF Uploaded - Wrong Bill No inside PDF (Printed: {printed_bill})"
        if (fn_num is not None and pr_num is not None and fn_num != pr_num)
        else f"Duplicate PDF Skipped (Printed: {printed_bill})"
    )
    out_rows = []
    for row in invoice_rows:
        out = {"Missing / Expected Bill No": exp_str, "Status": status_msg, "PDF Printed Bill No": printed_bill}
        for col in MISSING_COLUMNS[3:]:
            out[col] = row.get(col, None)
        out_rows.append(out)
    return out_rows


def process_pdf_batch(pdf_items: List[Tuple[str, bytes]], overwrite_duplicates: bool):
    total_pdfs = len(pdf_items)
    if total_pdfs == 0:
        st.warning("Koi valid PDF file nahi mili.")
        return

    existing_bills = set()
    if not st.session_state.master_df.empty and "Bill No" in st.session_state.master_df.columns:
        existing_bills = set(st.session_state.master_df["Bill No"].astype(str).str.strip())

    new_rows, new_skipped_rows, skipped_files, error_files = [], [], [], []
    added_bills_count = 0
    progress_bar, status_text = st.progress(0), st.empty()

    parsed_results = []
    with ThreadPoolExecutor(max_workers=8) as executor:
        futures = {executor.submit(parse_pdf_invoice, fbytes, fname): fname for fname, fbytes in pdf_items}
        for done_idx, future in enumerate(as_completed(futures), start=1):
            fname = futures[future]
            try:
                parsed_results.append((fname, future.result(), None))
            except Exception as e:
                parsed_results.append((fname, None, str(e)))
            progress_bar.progress(done_idx / total_pdfs)
            status_text.text(f"Extracted {done_idx}/{total_pdfs} files...")

    status_text.empty()
    progress_bar.empty()
    parsed_results.sort(key=lambda x: x[0])

    for fname, invoice_rows, err in parsed_results:
        if err:
            error_files.append(f"{fname}: {err}")
            continue
        bill_no_str = str(invoice_rows[0]["Bill No"]).strip()
        if bill_no_str in existing_bills and not overwrite_duplicates:
            skipped_files.append(f"{fname} (Bill No: {bill_no_str})")
            new_skipped_rows.extend(build_skipped_rows(fname, invoice_rows))
        else:
            if bill_no_str in existing_bills and overwrite_duplicates:
                st.session_state.master_df = st.session_state.master_df[
                    st.session_state.master_df["Bill No"].astype(str).str.strip() != bill_no_str
                ]
            new_rows.extend(invoice_rows)
            existing_bills.add(bill_no_str)
            added_bills_count += 1

    if new_rows:
        st.session_state.master_df = reorder_columns(sort_by_bill_no(
            pd.concat([st.session_state.master_df, pd.DataFrame(new_rows)], ignore_index=True)
        ))
        if not st.session_state.skipped_df.empty:
            added_nums = set(st.session_state.master_df["Bill No"].apply(extract_bill_number_int).dropna().astype(int).tolist())
            st.session_state.skipped_df = st.session_state.skipped_df[
                ~st.session_state.skipped_df["Missing / Expected Bill No"].apply(extract_bill_number_int).isin(added_nums)
            ].reset_index(drop=True)
        st.success(f"✅ {added_bills_count} naye invoice ({len(new_rows)} metal-wise rows) add ho gaye!")

    if new_skipped_rows:
        new_skip_df = pd.DataFrame(new_skipped_rows)
        if not st.session_state.skipped_df.empty:
            existing_sources = set(new_skip_df["Source File"].astype(str).tolist())
            st.session_state.skipped_df = st.session_state.skipped_df[
                ~st.session_state.skipped_df["Source File"].astype(str).isin(existing_sources)
            ]
        st.session_state.skipped_df = pd.concat([st.session_state.skipped_df, new_skip_df], ignore_index=True)[MISSING_COLUMNS]

    if skipped_files:
        st.info("⏭️ Duplicate/mismatch invoices `Missing_Invoices` sheet me full details ke saath save kiye gaye hain: " + ", ".join(skipped_files))
    if error_files:
        with st.expander(f"⚠️ {len(error_files)} files me issue aaya"):
            for err in error_files:
                st.write(err)


def find_missing_invoices(master_df: pd.DataFrame, skipped_df: pd.DataFrame) -> pd.DataFrame:
    if master_df.empty or "Bill No" not in master_df.columns:
        return pd.DataFrame(columns=MISSING_COLUMNS)
    valid_nums = master_df["Bill No"].apply(extract_bill_number_int).dropna().astype(int).unique().tolist()
    if not valid_nums:
        return pd.DataFrame(columns=MISSING_COLUMNS)

    existing_set = set(valid_nums)
    start_num = 1 if min(valid_nums) > 1 else min(valid_nums)
    missing_nums = [n for n in range(start_num, max(valid_nums) + 1) if n not in existing_set]

    skipped_by_num, unmatched = {}, []
    if not skipped_df.empty:
        for _, r in skipped_df.iterrows():
            rd = r.to_dict()
            exp_num = extract_bill_number_int(rd.get("Missing / Expected Bill No", ""))
            if exp_num is not None and exp_num in missing_nums:
                skipped_by_num.setdefault(exp_num, []).append(rd)
            elif exp_num is None or exp_num not in existing_set:
                unmatched.append(rd)

    final_rows = []
    for m in missing_nums:
        if m in skipped_by_num:
            final_rows.extend(skipped_by_num[m])
        else:
            blank = {col: None for col in MISSING_COLUMNS}
            blank["Missing / Expected Bill No"] = f"{m:02d}"
            blank["Status"] = "PDF Not Uploaded"
            final_rows.append(blank)
    final_rows.extend(unmatched)
    return pd.DataFrame(final_rows)[MISSING_COLUMNS] if final_rows else pd.DataFrame(columns=MISSING_COLUMNS)


@st.cache_data(show_spinner=False)
def generate_excel_bytes(
    master_df: pd.DataFrame,
    missing_df: pd.DataFrame,
    company_name: str,
    company_address: str,
    company_gstin: str,
    company_pan: str,
) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        master_df.to_excel(writer, sheet_name="Master_Invoice_Data", index=False, startrow=4)
        missing_df.to_excel(writer, sheet_name="Missing_Invoices", index=False)

        wb = writer.book
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        company_bg = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        not_uploaded_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        mismatch_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

        # Alternate invoice colors & borders for clear invoice separation
        inv_fill_1 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        inv_fill_2 = PatternFill(start_color="EAF1FB", end_color="EAF1FB", fill_type="solid")
        thin_side = Side(style="thin", color="D9D9D9")
        thick_bottom = Side(style="medium", color="1F4E78")
        normal_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        end_inv_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thick_bottom)

        ws = wb["Master_Invoice_Data"]
        num_cols = max(len(master_df.columns), 1)
        last_col = get_column_letter(num_cols)

        ws.merge_cells(f"A1:{last_col}1")
        ws["A1"] = company_name
        ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws["A1"].fill = company_bg
        ws.row_dimensions[1].height = 24

        ws.merge_cells(f"A2:{last_col}2")
        ws["A2"] = f"Address: {company_address}"
        ws["A2"].font = Font(name="Calibri", size=11)
        ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
        ws["A2"].fill = company_bg
        ws.row_dimensions[2].height = 20

        ws.merge_cells(f"A3:{last_col}3")
        ws["A3"] = f"GSTIN: {company_gstin}   |   PAN: {company_pan}"
        ws["A3"].font = Font(name="Calibri", size=11, bold=True)
        ws["A3"].alignment = Alignment(horizontal="left", vertical="center")
        ws["A3"].fill = company_bg
        ws.row_dimensions[3].height = 20
        ws.row_dimensions[4].height = 10

        ws.freeze_panes = "A6"
        ws.auto_filter.ref = f"A5:{last_col}{5 + len(master_df)}"
        for cell in ws[5]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # Find Bill No column index dynamically
        bill_col_idx = 2
        for c_idx in range(1, num_cols + 1):
            if str(ws.cell(row=5, column=c_idx).value or "").strip() == "Bill No":
                bill_col_idx = c_idx
                break

        # Apply alternate shading + thick bottom border at the end of every invoice
        prev_bill = None
        use_alt_color = False
        for row_idx in range(6, ws.max_row + 1):
            curr_bill = str(ws.cell(row=row_idx, column=bill_col_idx).value or "").strip()
            next_bill = (
                str(ws.cell(row=row_idx + 1, column=bill_col_idx).value or "").strip()
                if row_idx < ws.max_row
                else None
            )

            if prev_bill is not None and curr_bill != prev_bill:
                use_alt_color = not use_alt_color
            prev_bill = curr_bill

            row_fill = inv_fill_2 if use_alt_color else inv_fill_1
            is_last_row_of_invoice = (next_bill is None) or (next_bill != curr_bill)
            row_border = end_inv_border if is_last_row_of_invoice else normal_border

            for col_idx in range(1, num_cols + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.fill = row_fill
                cell.border = row_border

        # Column widths, wrap text & Mismatch highlight
        for col_idx in range(1, num_cols + 1):
            hdr = str(ws.cell(row=5, column=col_idx).value or "")
            max_len = len(hdr)
            for row_idx in range(6, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                val = str(cell.value) if cell.value is not None else ""
                max_len = max(max_len, len(val))
                if "Remark" in hdr:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                if hdr == "Check Status" and "Mismatch" in val:
                    cell.fill = mismatch_fill
            ws.column_dimensions[get_column_letter(col_idx)].width = 50 if "Remark" in hdr else min(max_len + 4, 38)

        # --- Style Missing_Invoices ---
        ws_miss = wb["Missing_Invoices"]
        ws_miss.freeze_panes = "A2"
        ws_miss.auto_filter.ref = ws_miss.dimensions
        for cell in ws_miss[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        miss_cols = max(len(missing_df.columns), 1)
        for r_idx in range(2, ws_miss.max_row + 1):
            st_val = str(ws_miss.cell(row=r_idx, column=2).value or "")
            r_fill = not_uploaded_fill if "Not Uploaded" in st_val else mismatch_fill
            for c_idx in range(1, miss_cols + 1):
                ws_miss.cell(row=r_idx, column=c_idx).fill = r_fill
        for c_idx in range(1, miss_cols + 1):
            hdr = str(ws_miss.cell(row=1, column=c_idx).value or "")
            max_len = max((len(str(ws_miss.cell(row=r, column=c_idx).value or "")) for r in range(1, ws_miss.max_row + 1)), default=10)
            ws_miss.column_dimensions[get_column_letter(c_idx)].width = 50 if "Remark" in hdr else min(max_len + 4, 38)

    return output.getvalue()


if "master_df" not in st.session_state:
    st.session_state.master_df = pd.DataFrame()
if "skipped_df" not in st.session_state:
    st.session_state.skipped_df = pd.DataFrame(columns=MISSING_COLUMNS)

with st.sidebar:
    st.header("🏢 Saikrupa Header (Top 3 Rows)")
    comp_name = st.text_input("Company Name (Row 1)", value="SAIKRUPA ENTERPRISES")
    comp_address = st.text_area("Address (Row 2)", value="At. Khandwal, Post. Amane, Tal. Bhiwandi, Dist. Thane.", height=70)
    comp_gstin = st.text_input("GSTIN (Row 3)", value="27AZRPP3943M1ZH")
    comp_pan = st.text_input("PAN No (Row 3)", value="AZRPP3943M")

    st.divider()
    st.subheader("1️⃣ Purana Master Excel Load Karein")
    with st.form("load_excel_form", clear_on_submit=True):
        master_excel = st.file_uploader("Upload Existing Master Excel (.xlsx)", type=["xlsx"])
        load_clicked = st.form_submit_button("📥 Load Master Excel", use_container_width=True)

    if load_clicked and master_excel is not None:
        try:
            st.session_state.master_df, st.session_state.skipped_df = load_existing_master_excel(master_excel)
            st.success(f"✅ {st.session_state.master_df['Bill No'].nunique()} purane invoices load ho gaye!")
        except Exception as e:
            st.error(f"Error: {e}")

    st.divider()
    overwrite_duplicates = st.checkbox("Duplicate Bill No. overwrite karein", value=False)
    if st.button("🗑️ Clear Current Session Data", use_container_width=True):
        st.session_state.master_df = pd.DataFrame()
        st.session_state.skipped_df = pd.DataFrame(columns=MISSING_COLUMNS)
        st.rerun()

st.subheader("2️⃣ Invoices Upload Karein")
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
        direct_clicked = st.form_submit_button("⚡ Extract & Update Excel Data", type="primary", use_container_width=True)
    if direct_clicked and uploaded_files:
        with st.spinner("Files unpack ho rahi hain..."):
            pdf_items = extract_pdfs_from_uploads(uploaded_files)
        process_pdf_batch(pdf_items, overwrite_duplicates)

if not st.session_state.master_df.empty:
    st.divider()
    missing_df = find_missing_invoices(st.session_state.master_df, st.session_state.skipped_df)
    if not missing_df.empty:
        unique_missing = missing_df["Missing / Expected Bill No"].dropna().astype(str).unique().tolist()
        st.warning(f"⚠️ **Missing / Mismatch Invoice Notification:** {', '.join(unique_missing)}")
    else:
        st.success("✅ Koi bhi invoice number sequence me missing nahi hai!")

    mismatch_count = int(st.session_state.master_df["Check Status"].astype(str).str.contains("Mismatch", na=False).sum()) if "Check Status" in st.session_state.master_df.columns else 0
    if mismatch_count > 0:
        st.error(f"⚠️ {mismatch_count} invoice(s) me calculated total aur PDF Printed Total me difference hai — 'Check Status' column filter karke check karein.")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Invoices", st.session_state.master_df["Bill No"].nunique())
    col2.metric("Total Trips", int(st.session_state.master_df["Trips"].sum()))
    col3.metric("Total TON", f"{st.session_state.master_df['TON'].sum():,.2f}")
    col4.metric("Grand Total (₹)", f"₹ {st.session_state.master_df['Invoice Grand Total'].sum():,.2f}")

    tab1, tab2 = st.tabs(["📊 Master Invoice Data (Metal-Wise)", "⚠️ Missing Invoices (With Full Details)"])
    with tab1:
        st.markdown(f"**{comp_name.strip()}** | Address: {comp_address.strip()} | GSTIN: `{comp_gstin.strip()}` | PAN: `{comp_pan.strip()}`")
        st.dataframe(st.session_state.master_df, use_container_width=True, hide_index=True)
    with tab2:
        st.dataframe(missing_df, use_container_width=True, hide_index=True) if not missing_df.empty else st.write("No missing invoices found.")

    excel_bytes = generate_excel_bytes(
        st.session_state.master_df, missing_df, comp_name.strip(), comp_address.strip(), comp_gstin.strip(), comp_pan.strip()
    )
    st.download_button(
        label="⬇️ Download Updated Master Excel (.xlsx)",
        data=excel_bytes,
        file_name=f"Invoice_Master_Data_{datetime.now().strftime('%d%m%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
