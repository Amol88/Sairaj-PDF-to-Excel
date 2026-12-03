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

    # --- 1. Populate Sales_Data (Up to 10,000 Rows + Excel Table for Auto-Fill on Insert) ---
    ws_s = wb["Sales_Data"] if "Sales_Data" in wb.sheetnames else wb.create_sheet("Sales_Data")
    # Remove any old tables before clearing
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
    last_data_row = total_rows_target + 1  # Row 2 to Row 10001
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

    # Fill live insert-safe formulas for ALL rows from Row 2 up to Row 10001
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

    # Convert Sales_Data into an Excel Table so inserting a row anywhere auto-fills all formulas!
    last_col_letter = get_column_letter(len(full_sales_headers))
    tab = Table(displayName="SalesDataTable", ref=f"A1:{last_col_letter}{last_data_row}")
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight9", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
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

    # --- 3. Automate 'Single-Page Tax Invoice' up to 10,000+ rows ---
    if has_single_page and not sales_df.empty:
        first_inv = clean_invoice_no_val(sales_df.iloc[0]["Invoice No."])
        automate_single_page_tax_invoice(wb["Single-Page Tax Invoice"], first_inv, R_REF)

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
