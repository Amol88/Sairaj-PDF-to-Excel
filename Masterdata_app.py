def automate_single_page_tax_invoice(ws_inv, first_inv_no, max_sales_row: int, max_trips_in_data: int = 22):
    """
    Auto-expands Trip-Wise Dispatch rows beyond 22 trips (handles 28, 40, 60+ trips)
    and shifts all merged footer cells & GST formulas cleanly.
    """
    R = max(max_sales_row, 10005)
    yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    # Calculate required dispatch rows (min 20 rows = 40 trips; expands automatically if more)
    needed_rows = max(20, math.ceil(max_trips_in_data / 2) + 5)
    extra_rows = max(0, needed_rows - 11)

    if extra_rows > 0:
        # 1. Save & unmerge all merged cells below row 36 before inserting rows
        footer_merges = [
            (m.min_row, m.min_col, m.max_row, m.max_col)
            for m in list(ws_inv.merged_cells.ranges)
            if m.min_row >= 37
        ]
        for min_r, min_c, max_r, max_c in footer_merges:
            ws_inv.unmerge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

        # 2. Insert extra dispatch rows at Row 37
        ws_inv.insert_rows(37, amount=extra_rows)

        # 3. Copy styling & height from Row 36 to newly inserted rows
        src_height = ws_inv.row_dimensions[36].height
        for new_r in range(37, 37 + extra_rows):
            if src_height:
                ws_inv.row_dimensions[new_r].height = src_height
            for c in range(1, 16):
                src_cell = ws_inv.cell(row=36, column=c)
                dst_cell = ws_inv.cell(row=new_r, column=c)
                if src_cell.has_style:
                    dst_cell.font = copy(src_cell.font)
                    dst_cell.border = copy(src_cell.border)
                    dst_cell.fill = copy(src_cell.fill)
                    dst_cell.alignment = copy(src_cell.alignment)
                    dst_cell.number_format = src_cell.number_format

        # 4. Re-merge footer cells shifted down by extra_rows
        for min_r, min_c, max_r, max_c in footer_merges:
            ws_inv.merge_cells(
                start_row=min_r + extra_rows,
                start_column=min_c,
                end_row=max_r + extra_rows,
                end_column=max_c,
            )

    num_dispatch_rows = 11 + extra_rows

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
    f_row = 38 + extra_rows
    state_lookup = 'LOWER(TRIM(IFERROR(INDEX(Party_Master!$E$2:$E$1000,MATCH($A$7,Party_Master!$A$2:$A$1000,0)),"Maharashtra")))'
    ws_inv[f"M{f_row}"] = "=N22"
    ws_inv[f"I{f_row+1}"] = f'=IF({state_lookup}="maharashtra","Add: CGST @ 2.5%","Add: IGST @ 5%")'
    ws_inv[f"M{f_row+1}"] = f'=IF({state_lookup}="maharashtra",ROUND(M{f_row}*0.025,2),ROUND(M{f_row}*0.05,2))'
    ws_inv[f"I{f_row+2}"] = f'=IF({state_lookup}="maharashtra","Add: SGST @ 2.5%","")'
    ws_inv[f"M{f_row+2}"] = f'=IF({state_lookup}="maharashtra",ROUND(M{f_row}*0.025,2),0)'
    ws_inv[f"M{f_row+3}"] = f"=ROUND(SUM(M{f_row}:M{f_row+2}),0)-SUM(M{f_row}:M{f_row+2})"
    ws_inv[f"M{f_row+4}"] = f"=ROUND(SUM(M{f_row}:M{f_row+2}),0)"
    ws_inv[f"A{f_row+1}"] = ""
