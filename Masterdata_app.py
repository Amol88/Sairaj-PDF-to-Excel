def parse_pdf_invoice_tripwise(pdf_bytes: bytes, source_filename: str) -> List[dict]:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    if not reader.pages:
        raise ValueError("PDF me koi page nahi mila.")

    p1_text = reader.pages[0].extract_text(extraction_mode="layout") or ""
    if not p1_text.strip():
        raise ValueError("Is PDF me readable text nahi hai (scanned image PDF ho sakta hai).")

    p1_lines = p1_text.splitlines()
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
                invoice_date = parse_date_ddmmmyyyy(m_date.group(1))
    if not bill_no:
        m_fn = re.match(r"^\s*(\d+)", source_filename)
        if m_fn:
            bill_no = m_fn.group(1)

    # 2. Party Name (Bill To Name)
    bill_to_idx, gst_idx, ship_col = None, None, None
    for idx, line in enumerate(p1_lines):
        if bill_to_idx is None and re.search(r"Bill\s*To", line, re.IGNORECASE):
            bill_to_idx = idx
        if gst_idx is None and re.search(r"GST\s*NO", line, re.IGNORECASE):
            gst_idx = idx
            break
    if bill_to_idx is None and bill_no_idx is not None:
        bill_to_idx = bill_no_idx

    party_name = ""
    if bill_to_idx is not None and gst_idx is not None:
        for line in p1_lines[bill_to_idx:gst_idx]:
            m_ship = re.search(r"Shipping\s*Ad+ress?\s*[:\-]?", line, re.IGNORECASE)
            if m_ship:
                ship_col = m_ship.start()
                break
        for line in p1_lines[bill_to_idx + 1 : gst_idx]:
            if not line.strip():
                continue
            left_part = line[:ship_col].strip() if (ship_col is not None and len(line) > ship_col) else re.sub(
                r"Shipping\s*Ad+ress?\s*[:\-]?.*$", "", line, flags=re.IGNORECASE
            ).strip()
            if left_part:
                party_name = left_part
                break

    # 3. HSN Code
    hsn_code = ""
    for line in p1_lines:
        m_hsn = re.search(r"HSN\s*CODE\.?\s*[:\-]?\s*([0-9]+)", line, re.IGNORECASE)
        if m_hsn:
            hsn_code = m_hsn.group(1).strip()
            break

    # 4. Extract Page 1 Table Rows (even if Date / Challan / Vehicle are missing)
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

    # 5. Extract Page 2+ Challan / Dispatch Table (Works even if Date / Challan / Vehicle is missing!)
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
                # Strip Sr. No. before date
                dispatch_slice = s[m_dt.start() : m_ton_end.start()].strip()
            else:
                # Date is missing — strip leading Sr. No. (e.g. "1   ") if present
                dispatch_slice = re.sub(r"^\d+\s{2,}", "", s[: m_ton_end.start()].strip()).strip()

            if not dispatch_slice:
                continue

            d_date, challan_no, veh_no, metal_norm = extract_dispatch_fields_smart(dispatch_slice)

            # Accept row if ANY valid field (Metal, Date, Vehicle, or Challan) is present
            if metal_norm or d_date or veh_no or challan_no:
                p2_dispatch_rows.append({
                    "dispatch_date": d_date,
                    "challan_no": challan_no,
                    "vehicle_no": veh_no,
                    "metal_type": metal_norm,
                    "ton": ton_val,
                    "rate": summary_rates.get(metal_norm, 0.0),
                })

    # 6. Build 1 Row per Trip (Page 2 trips > Page 1 trips + summary)
    if p2_dispatch_rows:
        final_trips = p2_dispatch_rows
    elif p1_dispatch_rows:
        final_trips = p1_summary_rows + p1_dispatch_rows
    else:
        final_trips = p1_summary_rows

    bill_no_clean = str(bill_no).strip()
    rows = []
    for t in final_trips:
        ton = round(float(t["ton"]), 2)
        rate = round(float(t["rate"]), 2)
        rows.append({
            "Bill No": bill_no_clean,
            "Invoice Date": invoice_date,
            "Party Name": party_name,
            "Dispatch Date": t["dispatch_date"],
            "Challan No": t["challan_no"],
            "Vehicle No": t["vehicle_no"],
            "Metal Type": t["metal_type"],
            "HSN Code": hsn_code,
            "TON": ton,
            "Rate": rate,
            "Note": "",
            "Amount": round(ton * rate, 2),
        })

    if not rows:
        rows.append({
            "Bill No": bill_no_clean,
            "Invoice Date": invoice_date,
            "Party Name": party_name,
            "Dispatch Date": "",
            "Challan No": "",
            "Vehicle No": "",
            "Metal Type": "",
            "HSN Code": hsn_code,
            "TON": 0.0,
            "Rate": 0.0,
            "Note": "",
            "Amount": 0.0,
        })

    return rows
