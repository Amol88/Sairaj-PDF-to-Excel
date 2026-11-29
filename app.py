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
st.caption("Smart Order-Independent Parser • Formula-Based Excel • Single Merged Remark • Google Drive Fast Import")

DATE_PAT = r"(?:\d{1,2}[-/\.](?:[A-Za-z]{3,9}|\d{1,2})[-/\.]\d{2,4})"
MONTH_YR_PAT = r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*[-\s/]?\d{2,4}\b"
NUM_PAT = r"\d+(?:,\d+)*(?:\.\d+)?"
VEH_PAT = r"\b(?:[A-Z]{2}\s*-?\s*\d{1,2}\s*-?\s*[A-Z]{1,3}\s*-?\s*\d{1,4}|[A-Z]{2,3}\s*-?\s*\d{3,4})\b"
# Known building material patterns — detected anywhere in the row regardless of column order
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

MASTER_COLUMNS = [
    "Invoice Date", "Bill No", "Bill To Name", "Bill To Address",
    "Shipping Address", "Customer GST/PAN", "Customer State", "HSN Code",
    "Trips", "Metal Type", "TON", "Rate", "Amount (TON x Rate)",
    "Gross Total", "CGST (2.5%)", "SGST (2.5%)", "IGST (5%)",
    "Invoice Round Off", "Invoice Grand Total", "PDF Printed Total",
    "Check Status", "Remark (Disp Date - Ch No - Veh No)", "Source File",
]

MISSING_COLUMNS = [
    "Missing / Expected Bill No", "Status", "PDF Printed Bill No",
    "Invoice Date", "Bill To Name", "Bill To Address",
    "Shipping Address", "Customer GST/PAN", "Customer State", "HSN Code",
    "Trips", "Metal Type", "TON", "Rate", "Amount (TON x Rate)",
    "Gross Total", "CGST (2.5%)", "SGST (2.5%)", "IGST (5%)",
    "Invoice Round Off", "Invoice Grand Total", "PDF Printed Total",
    "Check Status", "Remark (Disp Date - Ch No - Veh No)", "Source File",
]

BILL_HEADER_MERGE_COLS = [
    "Invoice Date", "Bill No", "Bill To Name", "Bill To Address",
    "Shipping Address", "Customer GST/PAN", "Customer State", "HSN Code",
]

INVOICE_TOTAL_MERGE_COLS = [
    "Gross Total", "CGST (2.5%)", "SGST (2.5%)", "IGST (5%)",
    "Invoice Round Off", "Invoice Grand Total", "PDF Printed Total",
    "Check Status", "Remark (Disp Date - Ch No - Veh No)", "Source File",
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
    m = re.sub(r"^M\.?\s*SAND$", "M. SAND", m)
    m = re.sub(r"^R\.?\s*SAND$", "R. SAND", m)
    m = re.sub(r"^G\.?\s*S\.?\s*B\.?$", "GSB", m)
    return m


def to_float(val: str) -> float:
    return float(str(val).replace(",", "").strip())


def extract_bill_number_int(bill_no: str) -> Optional[int]:
    digits = re.findall(r"\d+", str(bill_no))
    return int(digits[-1]) if digits else None


def extract_filename_bill_int(filename: str) -> Optional[int]:
    m = re.match(r"^\s*(\d+)", str(filename).strip())
    return int(m.group(1)) if m else None


def extract_pdf_printed_total(p1_lines: List[str]) -> Optional[float]:
    for line in p1_lines:
        m = re.search(rf"(?<!Gross\s)\bTotal\b\s*[:\-]?\s*({NUM_PAT})", line, re.IGNORECASE)
        if m:
            return to_float(m.group(1))
    return None


def extract_header_dispatch_fallback(p1_lines: List[str]) -> Tuple[str, str, str]:
    """Reads Challan Date, Challan No, Vehicle No from header box if not marked 'Attached'."""
    h_date, h_challan, h_veh = "", "", ""
    for line in p1_lines[:25]:
        if not h_challan:
            m_ch = re.search(r"Challan\s*No\.?\s*[:\-]?\s*([A-Za-z0-9/\-]+)", line, re.IGNORECASE)
            if m_ch and "attach" not in m_ch.group(1).lower():
                h_challan = m_ch.group(1).strip()
        if not h_date:
            m_dt = re.search(r"Challan\s*Date\s*[:\-]?\s*(" + DATE_PAT + r")", line, re.IGNORECASE)
            if m_dt:
                h_date = parse_date_ddmmyyyy(m_dt.group(1))
        if not h_veh:
            m_vh = re.search(r"Vehic(?:le|al)\s*No\.?\s*[:\-]?\s*(.+?)(?:\s{3,}|$)", line, re.IGNORECASE)
            if m_vh and "attach" not in m_vh.group(1).lower():
                val = m_vh.group(1).strip()
                if val:
                    h_veh = re.sub(r"\s+", " ", val.upper())
    return h_date, h_challan, h_veh


def extract_dispatch_fields_smart(text: str) -> Tuple[str, str, str, str]:
    """
    Order-independent token extractor for manual invoices.
    Plucks Date, Metal Type, Vehicle No, and Challan No from ANY column position.
    """
    work = text.strip()

    # 1. Pluck Dispatch Date anywhere
    d_date = ""
    m_dt = re.search(DATE_PAT, work)
    if m_dt:
        d_date = parse_date_ddmmyyyy(m_dt.group(0))
        work = (work[: m_dt.start()] + "  " + work[m_dt.end() :]).strip()

    # 2. Remove standalone Month-Year labels like "Mar-26", "Apr-26"
    work = re.sub(MONTH_YR_PAT, "  ", work, flags=re.IGNORECASE).strip()

    # 3. Pluck Known Metal Type anywhere (before Vehicle/Challan so "10 MM" or "C. SAND" is never confused)
    metal_raw = ""
    m_met = re.search(METAL_PAT, work, re.IGNORECASE)
    if m_met:
        metal_raw = m_met.group(0).strip()
        work = (work[: m_met.start()] + "  " + work[m_met.end() :]).strip()

    # 4. Pluck Vehicle No anywhere (full or short format)
    veh_no = ""
    m_vh = re.search(VEH_PAT, work, re.IGNORECASE)
    if m_vh:
        veh_no = re.sub(r"\s+", " ", m_vh.group(0).strip().upper())
        work = (work[: m_vh.start()] + "  " + work[m_vh.end() :]).strip()

    # 5. Classify remaining tokens into Challan No vs Fallback Metal Name
    rem_tokens = [c.strip() for c in re.split(r"\s{2,}", work) if c.strip()]
    challan_no = ""
    extra_metal_parts = []

    for tok in rem_tokens:
        # Pure number or numeric code (e.g. 427, 38, 12/26) -> Challan No
        if re.fullmatch(r"\d+(?:[/\-]\d+)?", tok):
            if not challan_no:
                challan_no = tok
        # Alphanumeric code with digits (if vehicle wasn't found yet)
        elif not veh_no and re.search(r"[A-Za-z]", tok) and re.search(r"\d", tok) and len(tok) <= 14:
            veh_no = re.sub(r"\s+", " ", tok.upper())
        else:
            extra_metal_parts.append(tok)

    # If known METAL_PAT didn't match, use remaining alphabetic text as Metal Type
    if not metal_raw and extra_metal_parts:
        candidate = " ".join(extra_metal_parts).strip()
        # Handle single-space "38 SOME METAL" or "SOME METAL 427"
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


def format_remark_entry(d_date: str, challan_no: str, veh_no: str) -> str:
    parts = [str(p).strip() for p in (d_date, challan_no, veh_no) if str(p).strip()]
    return " - ".join(parts)


def parse_pdf_invoice(pdf_bytes: bytes, source_filename: str) -> List[dict]:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    if not reader.pages:
        raise ValueError("PDF me koi page nahi mila.")

    p1_text = reader.pages[0].extract_text(extraction_mode="layout") or ""
    if not p1_text.strip():
        raise ValueError("Is PDF me readable text nahi hai (scanned image PDF ho sakta hai).")

    p1_lines = p1_text.splitlines()
    pdf_printed_total = extract_pdf_printed_total(p1_lines)
    hdr_date, hdr_challan, hdr_veh = extract_header_dispatch_fallback(p1_lines)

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

    # 5. Extract Page 1 Table Rows (Order-Independent)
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
            ton_val, rate_val, amt_val = to_float(ton_s), to_float(rate_s), to_float(amt_s)
            d_date, challan_no, veh_no, metal_norm = extract_dispatch_fields_smart(left_str)

            if not metal_norm:
                continue
            summary_rates[metal_norm] = rate_val

            if d_date or veh_no:
                p1_dispatch_rows.append({
                    "dispatch_date": d_date or hdr_date,
                    "challan_no": challan_no or hdr_challan,
                    "vehicle_no": veh_no or hdr_veh,
                    "metal_type": metal_norm,
                    "ton": ton_val,
                    "rate": rate_val,
                    "amount": amt_val,
                })
            else:
                p1_summary_rows.append({
                    "dispatch_date": hdr_date or invoice_date,
                    "challan_no": challan_no or hdr_challan,
                    "vehicle_no": hdr_veh,
                    "metal_type": metal_norm,
                    "ton": ton_val,
                    "rate": rate_val,
                    "amount": amt_val,
                })

    # 6. Extract Page 2+ Challan / Dispatch Table (Order-Independent)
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

            ton_val = to_float(m_ton_end.group(1))
            # Strip leading Sr. No. before date if present
            dispatch_slice = s[m_dt.start() : m_ton_end.start()].strip()
            d_date, challan_no, veh_no, metal_norm = extract_dispatch_fields_smart(dispatch_slice)

            if d_date or veh_no or challan_no:
                p2_dispatch_rows.append({
                    "dispatch_date": d_date,
                    "challan_no": challan_no,
                    "vehicle_no": veh_no,
                    "metal_type": metal_norm,
                    "ton": ton_val,
                    "rate": summary_rates.get(metal_norm, 0.0),
                })

    # 7. Group by (Metal Type, Rate) + Build ONE Combined Remark for the Entire Invoice
    grouped = OrderedDict()
    all_invoice_remarks: List[str] = []

    if p1_summary_rows and not p1_dispatch_rows:
        # 2-Page Invoice: Page 1 Summary has exact billed TON, Rate, Amount
        for s_item in p1_summary_rows:
            key = (s_item["metal_type"], float(s_item["rate"]))
            if key not in grouped:
                grouped[key] = {"metal_type": s_item["metal_type"], "rate": float(s_item["rate"]), "ton": 0.0, "trips": 0}
            grouped[key]["ton"] += float(s_item["ton"])

        if p2_dispatch_rows:
            for d_item in p2_dispatch_rows:
                rem_str = format_remark_entry(d_item["dispatch_date"], d_item["challan_no"], d_item["vehicle_no"])
                if rem_str:
                    all_invoice_remarks.append(rem_str)
                matched_key = next((k for k in grouped.keys() if k[0] == d_item["metal_type"]), None)
                if matched_key is not None:
                    grouped[matched_key]["trips"] += 1
            for k in grouped:
                if grouped[k]["trips"] == 0:
                    grouped[k]["trips"] = 1
        else:
            for k in grouped:
                grouped[k]["trips"] = 1
            hdr_rem = format_remark_entry(hdr_date, hdr_challan, hdr_veh)
            if hdr_rem:
                all_invoice_remarks.append(hdr_rem)
    else:
        # 1-Page Invoice: Combine all Page 1 rows so NO item is ever dropped
        all_p1_rows = p1_summary_rows + p1_dispatch_rows
        for item in (all_p1_rows or p2_dispatch_rows):
            key = (item["metal_type"], float(item["rate"]))
            if key not in grouped:
                grouped[key] = {"metal_type": item["metal_type"], "rate": float(item["rate"]), "ton": 0.0, "trips": 0}
            grouped[key]["ton"] += float(item["ton"])
            grouped[key]["trips"] += 1
            rem_str = format_remark_entry(item["dispatch_date"], item["challan_no"], item["vehicle_no"])
            if rem_str:
                all_invoice_remarks.append(rem_str)

    combined_invoice_remark = " | ".join(all_invoice_remarks)

    # 8. Calculate Invoice Totals (GST charged on Invoice's Total Amount)
    is_maharashtra = customer_state.lower() == "maharashtra"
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
            "Invoice Date": invoice_date, "Bill No": bill_no_clean,
            "Bill To Name": bill_to_name, "Bill To Address": bill_to_address, "Shipping Address": shipping_address,
            "Customer GST/PAN": customer_gst_pan, "Customer State": customer_state, "HSN Code": hsn_code,
            "Trips": 0, "TON": 0.0, "Rate": 0.0, "Amount (TON x Rate)": 0.0,
            "Gross Total": 0.0, "CGST (2.5%)": 0.0, "SGST (2.5%)": 0.0, "IGST (5%)": 0.0,
            "Invoice Round Off": 0.0, "Invoice Grand Total": 0.0, "PDF Printed Total": pdf_printed_total,
            "Check Status": check_status, "Remark (Disp Date - Ch No - Veh No)": combined_invoice_remark,
            "Source File": source_filename,
        })
        return [row]

    for idx, g in enumerate(grouped.values()):
        m_ton = round(g["ton"], 2)
        m_rate = round(g["rate"], 2)
        m_amount = round(m_ton * m_rate, 2)

        result_rows.append({
            "Invoice Date": invoice_date,
            "Bill No": bill_no_clean,
            "Bill To Name": bill_to_name,
            "Bill To Address": bill_to_address,
            "Shipping Address": shipping_address,
            "Customer GST/PAN": customer_gst_pan,
            "Customer State": customer_state,
            "HSN Code": hsn_code,
            "Trips": g["trips"],
            "Metal Type": g["metal_type"],
            "TON": m_ton,
            "Rate": m_rate,
            "Amount (TON x Rate)": m_amount,
            "Gross Total": inv_gross if idx == 0 else None,
            "CGST (2.5%)": inv_cgst if idx == 0 else None,
            "SGST (2.5%)": inv_sgst if idx == 0 else None,
            "IGST (5%)": inv_igst if idx == 0 else None,
            "Invoice Round Off": inv_round_off if idx == 0 else None,
            "Invoice Grand Total": inv_grand_total if idx == 0 else None,
            "PDF Printed Total": pdf_printed_total if idx == 0 else None,
            "Check Status": check_status if idx == 0 else None,
            "Remark (Disp Date - Ch No - Veh No)": combined_invoice_remark if idx == 0 else None,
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
    for c in MASTER_COLUMNS:
        if c not in df.columns:
            df[c] = None
    return df[MASTER_COLUMNS]


def recalculate_invoice_columns(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "Bill No" not in df.columns:
        return df

    df = df.copy()
    for col in BILL_HEADER_MERGE_COLS + ["Source File"]:
        if col in df.columns:
            df[col] = df[col].ffill()

    df["TON"] = pd.to_numeric(df["TON"], errors="coerce").fillna(0.0)
    df["Rate"] = pd.to_numeric(df["Rate"], errors="coerce").fillna(0.0)
    df["Amount (TON x Rate)"] = (df["TON"] * df["Rate"]).round(2)

    for col in ["Gross Total", "CGST (2.5%)", "SGST (2.5%)", "IGST (5%)", "Invoice Round Off", "Invoice Grand Total", "Check Status"]:
        df[col] = None

    bill_series = df["Bill No"].astype(str).str.strip()
    start_idx = 0
    n = len(df)
    while start_idx < n:
        b = bill_series.iloc[start_idx]
        end_idx = start_idx
        while end_idx + 1 < n and bill_series.iloc[end_idx + 1] == b:
            end_idx += 1

        gross = round(float(df["Amount (TON x Rate)"].iloc[start_idx : end_idx + 1].sum()), 2)
        state = str(df["Customer State"].iloc[start_idx] or "").strip().lower()
        if state == "maharashtra":
            cgst, sgst, igst = round(gross * 0.025, 2), round(gross * 0.025, 2), 0.0
        else:
            cgst, sgst, igst = 0.0, 0.0, round(gross * 0.05, 2)

        raw_tot = gross + cgst + sgst + igst
        grand = float(round(raw_tot))
        rnd_off = round(grand - raw_tot, 2)

        pdf_tot_val = pd.to_numeric(df["PDF Printed Total"].iloc[start_idx], errors="coerce")
        if pd.isna(pdf_tot_val):
            chk = "No PDF Total Found"
        elif abs(grand - float(pdf_tot_val)) <= 1.0:
            chk = "✅ Match"
        else:
            chk = f"⚠️ Mismatch (Diff: {round(grand - float(pdf_tot_val), 2)})"

        df.at[df.index[start_idx], "Gross Total"] = gross
        df.at[df.index[start_idx], "CGST (2.5%)"] = cgst
        df.at[df.index[start_idx], "SGST (2.5%)"] = sgst
        df.at[df.index[start_idx], "IGST (5%)"] = igst
        df.at[df.index[start_idx], "Invoice Round Off"] = rnd_off
        df.at[df.index[start_idx], "Invoice Grand Total"] = grand
        df.at[df.index[start_idx], "Check Status"] = chk

        if "Remark (Disp Date - Ch No - Veh No)" in df.columns:
            rems = [
                str(v).strip()
                for v in df["Remark (Disp Date - Ch No - Veh No)"].iloc[start_idx : end_idx + 1]
                if pd.notna(v) and str(v).strip()
            ]
            combined_rem = " | ".join(rems)
            for rr in range(start_idx, end_idx + 1):
                df.at[df.index[rr], "Remark (Disp Date - Ch No - Veh No)"] = combined_rem if rr == start_idx else None

        start_idx = end_idx + 1

    return df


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
    drop_cols = [
        c for c in ["Financial Year", "Bill No (Num)", "Company Name", "Company GSTIN", "Company PAN", "Company Details", "Line Total"]
        if c in df.columns
    ]
    if drop_cols:
        df = df.drop(columns=drop_cols)
    master_df = recalculate_invoice_columns(reorder_columns(df))

    skipped_df = pd.DataFrame(columns=MISSING_COLUMNS)
    if "Missing_Invoices" in xls.sheet_names:
        miss_df = pd.read_excel(io.BytesIO(raw_bytes), sheet_name="Missing_Invoices")
        if "Source File" in miss_df.columns:
            miss_df["Source File"] = miss_df["Source File"].ffill()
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


def apply_formulas_and_merges(
    ws,
    header_row: int,
    data_start_row: int,
    group_key_col_name: str,
    merge_header_cols: List[str],
    merge_total_cols: List[str],
    apply_zebra: bool = True,
):
    col_map: Dict[str, int] = {}
    for c_idx in range(1, ws.max_column + 1):
        hdr = str(ws.cell(row=header_row, column=c_idx).value or "").strip()
        if hdr:
            col_map[hdr] = c_idx

    key_col = col_map.get(group_key_col_name)
    if not key_col or ws.max_row < data_start_row:
        return

    ton_col = col_map.get("TON")
    rate_col = col_map.get("Rate")
    amt_col = col_map.get("Amount (TON x Rate)")
    gross_col = col_map.get("Gross Total")
    state_col = col_map.get("Customer State")
    cgst_col = col_map.get("CGST (2.5%)")
    sgst_col = col_map.get("SGST (2.5%)")
    igst_col = col_map.get("IGST (5%)")
    rnd_col = col_map.get("Invoice Round Off")
    grand_col = col_map.get("Invoice Grand Total")
    pdf_tot_col = col_map.get("PDF Printed Total")
    chk_col = col_map.get("Check Status")
    rem_col = col_map.get("Remark (Disp Date - Ch No - Veh No)")

    ton_L = get_column_letter(ton_col) if ton_col else ""
    rate_L = get_column_letter(rate_col) if rate_col else ""
    amt_L = get_column_letter(amt_col) if amt_col else ""
    gross_L = get_column_letter(gross_col) if gross_col else ""
    state_L = get_column_letter(state_col) if state_col else ""
    cgst_L = get_column_letter(cgst_col) if cgst_col else ""
    sgst_L = get_column_letter(sgst_col) if sgst_col else ""
    igst_L = get_column_letter(igst_col) if igst_col else ""
    grand_L = get_column_letter(grand_col) if grand_col else ""
    pdf_L = get_column_letter(pdf_tot_col) if pdf_tot_col else ""

    inv_fill_1 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    inv_fill_2 = PatternFill(start_color="EAF1FB", end_color="EAF1FB", fill_type="solid")
    mismatch_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    not_uploaded_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    thin_side = Side(style="thin", color="D9D9D9")
    thick_bottom = Side(style="medium", color="1F4E78")
    normal_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    end_inv_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thick_bottom)

    num_fmt_cols = {
        c for c in [ton_col, rate_col, amt_col, gross_col, cgst_col, sgst_col, igst_col, rnd_col, grand_col, pdf_tot_col]
        if c is not None
    }

    blocks: List[Tuple[int, int]] = []
    r = data_start_row
    while r <= ws.max_row:
        curr_key = str(ws.cell(row=r, column=key_col).value or "").strip()
        end_r = r
        while end_r + 1 <= ws.max_row:
            next_key = str(ws.cell(row=end_r + 1, column=key_col).value or "").strip()
            if curr_key and next_key == curr_key:
                end_r += 1
            else:
                break
        blocks.append((r, end_r))
        r = end_r + 1

    for block_idx, (s, e) in enumerate(blocks):
        status_text_col2 = str(ws.cell(row=s, column=2).value or "")
        is_not_uploaded = (not apply_zebra) and ("Not Uploaded" in status_text_col2)

        if apply_zebra:
            block_fill = inv_fill_2 if (block_idx % 2 == 1) else inv_fill_1
        else:
            block_fill = not_uploaded_fill if is_not_uploaded else mismatch_fill

        for row_idx in range(s, e + 1):
            if not is_not_uploaded and ton_col and rate_col and amt_col:
                ws.cell(row=row_idx, column=amt_col).value = f"=ROUND({ton_L}{row_idx}*{rate_L}{row_idx},2)"

            row_border = end_inv_border if row_idx == e else normal_border
            for c_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_idx, column=c_idx)
                cell.fill = block_fill
                cell.border = row_border
                if c_idx in num_fmt_cols:
                    cell.number_format = "#,##0.00"

        if not is_not_uploaded:
            if gross_col and amt_col:
                ws.cell(row=s, column=gross_col).value = f"=SUM({amt_L}{s}:{amt_L}{e})"
            if cgst_col and gross_col and state_col:
                ws.cell(row=s, column=cgst_col).value = f'=IF(LOWER(TRIM({state_L}{s}))="maharashtra",ROUND({gross_L}{s}*0.025,2),0)'
            if sgst_col and gross_col and state_col:
                ws.cell(row=s, column=sgst_col).value = f'=IF(LOWER(TRIM({state_L}{s}))="maharashtra",ROUND({gross_L}{s}*0.025,2),0)'
            if igst_col and gross_col and state_col:
                ws.cell(row=s, column=igst_col).value = f'=IF(LOWER(TRIM({state_L}{s}))="maharashtra",0,ROUND({gross_L}{s}*0.05,2))'
            if grand_col and gross_col and cgst_col and sgst_col and igst_col:
                ws.cell(row=s, column=grand_col).value = f"=ROUND({gross_L}{s}+{cgst_L}{s}+{sgst_L}{s}+{igst_L}{s},0)"
            if rnd_col and grand_col and gross_col and cgst_col and sgst_col and igst_col:
                ws.cell(row=s, column=rnd_col).value = f"=ROUND({grand_L}{s}-({gross_L}{s}+{cgst_L}{s}+{sgst_L}{s}+{igst_L}{s}),2)"
            if chk_col and grand_col and pdf_tot_col:
                old_chk = str(ws.cell(row=s, column=chk_col).value or "")
                ws.cell(row=s, column=chk_col).value = (
                    f'=IF({pdf_L}{s}="","No PDF Total Found",'
                    f'IF(ABS({grand_L}{s}-{pdf_L}{s})<=1,"✅ Match",'
                    f'"⚠️ Mismatch (Diff: "&ROUND({grand_L}{s}-{pdf_L}{s},2)&")"))'
                )
                if apply_zebra and "Mismatch" in old_chk:
                    for row_idx in range(s, e + 1):
                        ws.cell(row=row_idx, column=chk_col).fill = mismatch_fill

        if e > s:
            for col_name in merge_header_cols:
                c_idx = col_map.get(col_name)
                if not c_idx:
                    continue
                vals = {str(ws.cell(row=rr, column=c_idx).value or "").strip() for rr in range(s, e + 1)}
                if len(vals) <= 1:
                    ws.merge_cells(start_row=s, start_column=c_idx, end_row=e, end_column=c_idx)
                    ws.cell(row=s, column=c_idx).alignment = Alignment(vertical="center", wrap_text=True)

            for col_name in merge_total_cols:
                c_idx = col_map.get(col_name)
                if not c_idx:
                    continue
                ws.merge_cells(start_row=s, start_column=c_idx, end_row=e, end_column=c_idx)
                if c_idx == rem_col:
                    ws.cell(row=s, column=c_idx).alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)
                else:
                    ws.cell(row=s, column=c_idx).alignment = Alignment(
                        vertical="center", horizontal="right" if c_idx in num_fmt_cols else "center"
                    )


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

        apply_formulas_and_merges(
            ws=ws,
            header_row=5,
            data_start_row=6,
            group_key_col_name="Bill No",
            merge_header_cols=BILL_HEADER_MERGE_COLS,
            merge_total_cols=INVOICE_TOTAL_MERGE_COLS,
            apply_zebra=True,
        )

        for col_idx in range(1, num_cols + 1):
            hdr = str(ws.cell(row=5, column=col_idx).value or "")
            max_len = len(hdr)
            for row_idx in range(6, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                val = str(cell.value) if cell.value is not None else ""
                if not val.startswith("="):
                    max_len = max(max_len, len(val))
                if "Remark" in hdr:
                    cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
            if "Remark" in hdr:
                ws.column_dimensions[get_column_letter(col_idx)].width = 55
            elif hdr in ("Gross Total", "CGST (2.5%)", "SGST (2.5%)", "IGST (5%)", "Invoice Round Off", "Invoice Grand Total", "PDF Printed Total", "Amount (TON x Rate)"):
                ws.column_dimensions[get_column_letter(col_idx)].width = 18
            else:
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 38)

        ws_miss = wb["Missing_Invoices"]
        ws_miss.freeze_panes = "A2"
        ws_miss.auto_filter.ref = ws_miss.dimensions
        for cell in ws_miss[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        apply_formulas_and_merges(
            ws=ws_miss,
            header_row=1,
            data_start_row=2,
            group_key_col_name="Missing / Expected Bill No",
            merge_header_cols=["Missing / Expected Bill No", "Status", "PDF Printed Bill No"] + [c for c in BILL_HEADER_MERGE_COLS if c != "Bill No"],
            merge_total_cols=INVOICE_TOTAL_MERGE_COLS,
            apply_zebra=False,
        )

        miss_cols = max(len(missing_df.columns), 1)
        for c_idx in range(1, miss_cols + 1):
            hdr = str(ws_miss.cell(row=1, column=c_idx).value or "")
            max_len = len(hdr)
            for r in range(2, ws_miss.max_row + 1):
                val = str(ws_miss.cell(row=r, column=c_idx).value or "")
                if not val.startswith("="):
                    max_len = max(max_len, len(val))
                if "Remark" in hdr:
                    ws_miss.cell(row=r, column=c_idx).alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
            if "Remark" in hdr:
                ws_miss.column_dimensions[get_column_letter(c_idx)].width = 55
            elif hdr in ("Gross Total", "CGST (2.5%)", "SGST (2.5%)", "IGST (5%)", "Invoice Round Off", "Invoice Grand Total", "PDF Printed Total", "Amount (TON x Rate)"):
                ws_miss.column_dimensions[get_column_letter(c_idx)].width = 18
            else:
                ws_miss.column_dimensions[get_column_letter(c_idx)].width = min(max_len + 4, 38)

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
