def calc_d_metrics(target_df: pd.DataFrame, all_df: pd.DataFrame) -> pd.DataFrame:
    if target_df.empty:
        for col in ["D1", "D2", "D3"]:
            target_df[col] = pd.Series(dtype=float)
        return target_df

    d1_list, d2_list, d3_list = [], [], []
    # 只針對篩選出的股票取近 6 日收盤價
    filtered_history = all_df[all_df["股號"].isin(target_df["股號"])].sort_values("日期")

    for _, row in target_df.iterrows():
        sub = filtered_history[
            (filtered_history["市場別"] == row["市場別"]) &
            (filtered_history["股號"] == row["股號"])
        ]
        closes = sub["收盤價"].tail(6).tolist()
        if len(closes) == 6:
            A, B, C, D, E, F = closes
            d1 = round((D - A) - (F - D), 2)
            d2 = round((E - B) - (F - E), 2)
            d3 = round((F - C) - (F - F), 2)
        else:
            d1 = d2 = d3 = 0.0
        d1_list.append(d1)
        d2_list.append(d2)
        d3_list.append(d3)

    target_df = target_df.copy()
    target_df["D1"] = d1_list
    target_df["D2"] = d2_list
    target_df["D3"] = d3_list
    return target_df


def filter_72d_stocks(all_df: pd.DataFrame, base_date_str: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    base_day_df = all_df[all_df["日期"] == base_date_str].copy()
    if base_day_df.empty:
        print(f"基準日 {base_date_str} 無交易資料（可能為國定假日或尚未收盤），結束執行。")
        sys.exit(0)

    stats_72d = (
        all_df.groupby(["市場別", "股號"])["收盤價"]
        .agg(["min", "max", "count"])
        .reset_index()
        .rename(columns={"min": "72日最低收盤價", "max": "72日最高收盤價"})
    )
    stats_72d = stats_72d[stats_72d["count"] >= REQUIRED_TRADING_DAYS].drop(columns=["count"])
    merged = pd.merge(base_day_df, stats_72d, on=["市場別", "股號"], how="inner")
    close_r = merged["收盤價"].round(2)

    cond_72d_low = close_r == merged["72日最低收盤價"].round(2)
    cond_low_eq_close = (merged["最低價"] - merged["收盤價"]).abs() < 1e-6
    low_df = (
        merged[cond_72d_low & cond_low_eq_close]
        .drop(columns=["72日最高收盤價"])
        .sort_values(by=["市場別", "股號"])
        .reset_index(drop=True)
    )

    cond_72d_high = close_r == merged["72日最高收盤價"].round(2)
    cond_high_eq_close = (merged["最高價"] - merged["收盤價"]).abs() < 1e-6
    high_df = (
        merged[cond_72d_high & cond_high_eq_close]
        .drop(columns=["72日最低收盤價"])
        .sort_values(by=["市場別", "股號"])
        .reset_index(drop=True)
    )

    low_df = calc_d_metrics(low_df, all_df)
    high_df = calc_d_metrics(high_df, all_df)
    return low_df, high_df
def build_styled_sheet(ws, result_df, title_text, cond_desc, empty_msg, base_date_str, cache_hits, web_downloads, header_fill_hex):
    font_title = Font(name="PingFang TC", size=14, bold=True, color="1F2937")
    font_meta = Font(name="PingFang TC", size=10, bold=True, color="374151")
    font_cond = Font(name="PingFang TC", size=9, italic=True, color="4B5563")
    font_header = Font(name="PingFang TC", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="PingFang TC", size=11, color="111827")

    fill_header = PatternFill(start_color=header_fill_hex, end_color=header_fill_hex, fill_type="solid")
    fill_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    fill_meta = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")

    thin_side = Side(border_style="thin", color="D1D5DB")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    ws.merge_cells("A1:L1")
    ws["A1"] = title_text
    ws["A1"].font = font_title
    ws["A1"].alignment = align_left
    ws.row_dimensions[1].height = 28

    now_str = get_taiwan_now().strftime("%Y-%m-%d %H:%M")
    ws["A2"] = "基準日："
    ws["B2"] = base_date_str
    ws["C2"] = "符合檔數："
    ws["D2"] = f"{len(result_df)} 檔"
    ws["E2"] = "資料來源："
    ws["F2"] = f"快取 {cache_hits}天 / 下載 {web_downloads}天"
    ws["G2"] = "更新時間："
    ws.merge_cells("H2:L2")
    ws["H2"] = now_str
    ws.row_dimensions[2].height = 22
    for col_idx in range(1, 13):
        c = ws.cell(row=2, column=col_idx)
        c.font = font_meta
        c.fill = fill_meta
        c.alignment = align_center

    ws.merge_cells("A3:L3")
    ws["A3"] = cond_desc
    ws["A3"].font = font_cond
    ws["A3"].alignment = align_left
    ws.row_dimensions[3].height = 20

    headers = ["基準日", "市場別", "股號", "股名", "開盤價", "最高價", "最低價", "收盤價", "成交量(張)", "D1", "D2", "D3"]
    ws.row_dimensions[4].height = 26
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell

    ws.freeze_panes = "A5"

    if result_df.empty:
        ws.merge_cells("A5:L5")
        ws["A5"] = empty_msg
        ws["A5"].font = font_data
        ws["A5"].alignment = align_center
        ws.row_dimensions[5].height = 26
    else:
        for idx, row in result_df.iterrows():
            r = 5 + idx
            ws.row_dimensions[r].height = 23
            lots = int(round(int(row["成交量"]) / 1000.0))
            vals = [
                base_date_str,
                row["市場別"],
                str(row["股號"]),
                row["股名"],
                float(row["開盤價"]),
                float(row["最高價"]),
                float(row["最低價"]),
                float(row["收盤價"]),
                lots,
                float(row["D1"]),
                float(row["D2"]),
                float(row["D3"]),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row=r, column=c_idx, value=val)
                cell.font = font_data
                cell.border = border_cell
                if idx % 2 == 1:
                    cell.fill = fill_zebra
                if c_idx in (1, 2, 3):
                    cell.alignment = align_center
                    cell.number_format = "@"
                elif c_idx == 4:
                    cell.alignment = align_left
                elif c_idx == 9:
                    cell.alignment = align_right
                    cell.number_format = "#,##0"
                else:
                    cell.alignment = align_right
                    cell.number_format = "0.00"

    col_widths = {1: 13, 2: 9, 3: 9, 4: 13, 5: 10, 6: 10, 7: 10, 8: 10, 9: 13, 10: 10, 11: 10, 12: 10}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    def df_to_records(df: pd.DataFrame) -> list[dict]:
        items = []
        for _, r in df.iterrows():
            items.append({
                "market": r["市場別"],
                "code": str(r["股號"]),
                "name": r["股名"],
                "open": round(float(r["開盤價"]), 2),
                "high": round(float(r["最高價"]), 2),
                "low": round(float(r["最低價"]), 2),
                "close": round(float(r["收盤價"]), 2),
                "lots": int(round(int(r["成交量"]) / 1000.0)),
                "d1": round(float(r["D1"]), 2),
                "d2": round(float(r["D2"]), 2),
                "d3": round(float(r["D3"]), 2),
            })
        return items




