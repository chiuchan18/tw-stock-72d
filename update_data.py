# -*- coding: utf-8 -*-
import os
import sys
import json
import time
import warnings
from datetime import datetime, timedelta, timezone

import pandas as pd
import yfinance as yf
import twstock
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "docs")

RESULT_LOW_SHEET = "篩選結果_72日最低"
RESULT_HIGH_SHEET = "篩選結果_72日最高"
REQUIRED_TRADING_DAYS = 72


def get_taiwan_now() -> datetime:
    tz_tw = timezone(timedelta(hours=8))
    return datetime.now(tz_tw).replace(tzinfo=None)


def resolve_target_date() -> datetime:
    env_date = os.environ.get("TARGET_DATE", "").strip()
    if env_date:
        cleaned = env_date.replace("/", "-").replace(".", "-")
        for fmt in ("%Y-%m-%d", "%Y%m%d"):
            try:
                dt = datetime.strptime(cleaned, fmt)
                return datetime(dt.year, dt.month, dt.day)
            except ValueError:
                continue
        raise ValueError(f"日期格式錯誤：{env_date}")

    default_dt = get_taiwan_now()
    if default_dt.weekday() == 5:
        default_dt -= timedelta(days=1)
    elif default_dt.weekday() == 6:
        default_dt -= timedelta(days=2)
    return datetime(default_dt.year, default_dt.month, default_dt.day)


def is_common_stock(code: str) -> bool:
    code = str(code).strip()
    if len(code) != 4 or not code.isdigit():
        return False
    if code.startswith("00") or code.startswith("91"):
        return False
    return True


def fetch_stock_list() -> list[dict]:
    """直接從 twstock 內建離線資料庫讀取台股上市與上櫃普通股清單（免連網抓清單）"""
    stocks = []
    for code, info in twstock.codes.items():
        if not is_common_stock(code):
            continue
        if info.type != "股票":
            continue
        name = str(info.name).strip().upper()
        excluded_words = ("ETF", "ETN", "權證", "認購", "認售", "牛熊證", "受益憑證", "指數股票型", "槓桿", "反向")
        if any(word in name for word in excluded_words):
            continue
        if info.market == "上市":
            stocks.append({"code": code, "name": info.name, "market": "上市", "ticker": f"{code}.TW"})
        elif info.market == "上櫃":
            stocks.append({"code": code, "name": info.name, "market": "上櫃", "ticker": f"{code}.TWO"})
    return stocks


def collect_72_trading_days(base_dt: datetime) -> tuple[pd.DataFrame, int, int]:
    """使用 Yahoo 財經批次下載近 140 天歷史股價並截取滿 72 個交易日"""
    stocks = fetch_stock_list()
    print(f"已載入 {len(stocks)} 檔上市/上櫃普通股清單，開始透過 Yahoo 財經下載歷史股價...")

    if not stocks:
        return pd.DataFrame(), 0, 0

    ticker_map = {s["ticker"]: s for s in stocks}
    tickers = list(ticker_map.keys())

    start_dt = base_dt - timedelta(days=140)
    end_dt = base_dt + timedelta(days=1)
    start_str = start_dt.strftime("%Y-%m-%d")
    end_str = end_dt.strftime("%Y-%m-%d")

    records = []
    batch_size = 200
    for i in range(0, len(tickers), batch_size):
        batch = tickers[i : i + batch_size]
        print(f"  下載進度：{min(i + batch_size, len(tickers))} / {len(tickers)} 檔...")
        try:
            df_batch = yf.download(
                batch,
                start=start_str,
                end=end_str,
                group_by="ticker",
                auto_adjust=False,
                progress=False,
                threads=True,
            )
            if df_batch.empty:
                raise RuntimeError("Yahoo Finance 回傳空資料表，可能是連線、流量限制或服務暫時異常。")

            if isinstance(df_batch.columns, pd.MultiIndex):
                level0 = set(df_batch.columns.get_level_values(0))
                level1 = set(df_batch.columns.get_level_values(1))
            else:
                level0 = set()
                level1 = set()

            for t in batch:
                if isinstance(df_batch.columns, pd.MultiIndex):
                    if t in level0:
                        sub = df_batch[t].copy()
                    elif t in level1:
                        sub = df_batch.xs(t, axis=1, level=1).copy()
                    else:
                        continue
                elif len(batch) == 1:
                    sub = df_batch.copy()
                else:
                    raise RuntimeError("Yahoo Finance 回傳的欄位格式與預期不同，無法辨識股票代號。")

                required_cols = ["Close", "Open", "High", "Low"]
                if not all(col in sub.columns for col in required_cols):
                    continue
                sub = sub.dropna(subset=required_cols)
                if sub.empty:
                    continue

                info = ticker_map[t]
                for dt_idx, row in sub.iterrows():
                    d_str = dt_idx.strftime("%Y-%m-%d")
                    c_val = float(row["Close"])
                    o_val = float(row["Open"])
                    if c_val <= 0 or o_val <= 0:
                        continue
                    records.append({
                        "日期": d_str,
                        "市場別": info["market"],
                        "股號": info["code"],
                        "股名": info["name"],
                        "開盤價": round(o_val, 2),
                        "最高價": round(float(row["High"]), 2),
                        "最低價": round(float(row["Low"]), 2),
                        "收盤價": round(c_val, 2),
                        "成交量": int(row["Volume"]) if pd.notna(row["Volume"]) else 0,
                    })
        except Exception as e:
            raise RuntimeError(
                f"Yahoo Finance 第 {i // batch_size + 1} 批下載失敗；為避免產生不完整篩選結果，已停止更新。原因：{e}"
            ) from e
        time.sleep(0.5)

    if not records:
        return pd.DataFrame(), 0, 0

    full_df = pd.DataFrame(records)
    base_str = base_dt.strftime("%Y-%m-%d")
    full_df = full_df[full_df["日期"] <= base_str]
    all_dates = sorted(full_df["日期"].unique(), reverse=True)[:REQUIRED_TRADING_DAYS]
    selected_df = full_df[full_df["日期"].isin(all_dates)].copy()

    print(f"整理完成：共截取 {len(all_dates)} 個交易日，總計 {len(selected_df)} 筆日線資料。")
    return selected_df, 0, len(all_dates)


def calc_d_metrics(target_df: pd.DataFrame, all_df: pd.DataFrame) -> pd.DataFrame:
    if target_df.empty:
        for col in ["D1", "D2", "D3"]:
            target_df[col] = pd.Series(dtype=float)
        return target_df

    d1_list, d2_list, d3_list = [], [], []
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


def export_web_assets(low_df: pd.DataFrame, high_df: pd.DataFrame, base_date_str: str, cache_hits: int, web_downloads: int):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    excel_filename = f"篩選結果_{base_date_str}.xlsx"
    excel_path = os.path.join(OUTPUT_DIR, excel_filename)

    wb = openpyxl.Workbook()
    ws_low = wb.active
    ws_low.title = RESULT_LOW_SHEET
    build_styled_sheet(
        ws=ws_low, result_df=low_df,
        title_text=f"台股「72日收盤新低 + 最低價=收盤價」篩選結果（{base_date_str}）",
        cond_desc="條件：基準日收盤價 = 近72個交易日最低收盤價，且當日最低價 = 收盤價｜範圍：上市/上櫃普通股",
        empty_msg="該基準日無符合「72日收盤新低 且 最低價=收盤價」之個股。",
        base_date_str=base_date_str, cache_hits=cache_hits, web_downloads=web_downloads, header_fill_hex="B91C1C"
    )

    ws_high = wb.create_sheet(title=RESULT_HIGH_SHEET)
    build_styled_sheet(
        ws=ws_high, result_df=high_df,
        title_text=f"台股「72日收盤新高 + 最高價=收盤價」篩選結果（{base_date_str}）",
        cond_desc="條件：基準日收盤價 = 近72個交易日最高收盤價，且當日最高價 = 收盤價｜範圍：上市/上櫃普通股",
        empty_msg="該基準日無符合「72日收盤新高 且 最高價=收盤價」之個股。",
        base_date_str=base_date_str, cache_hits=cache_hits, web_downloads=web_downloads, header_fill_hex="15803D"
    )
    wb.save(excel_path)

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

    payload = {
        "base_date": base_date_str,
        "updated_at": get_taiwan_now().strftime("%Y-%m-%d %H:%M:%S"),
        "excel_file": excel_filename,
        "low_stocks": df_to_records(low_df),
        "high_stocks": df_to_records(high_df),
    }

    date_json_path = os.path.join(OUTPUT_DIR, f"{base_date_str}.json")
    with open(date_json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    history_dates = []
    for fname in os.listdir(OUTPUT_DIR):
        if len(fname) == 15 and fname.endswith(".json") and fname[:4].isdigit():
            history_dates.append(fname[:10])
    history_dates = sorted(list(set(history_dates)), reverse=True)

    history_path = os.path.join(OUTPUT_DIR, "history.json")
    with open(history_path, "w", encoding="utf-8") as f:
        json.dump({"dates": history_dates}, f, ensure_ascii=False, indent=2)

    if not history_dates or base_date_str == history_dates[0]:
        latest_path = os.path.join(OUTPUT_DIR, "latest.json")
        with open(latest_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)


def main() -> None:
    """下載股價、以指定日期之前最近交易日為基準，篩選並輸出網站與 Excel 資料。"""
    requested_dt = resolve_target_date()
    requested_str = requested_dt.strftime("%Y-%m-%d")
    print(f"指定查詢日期：{requested_str}")

    all_df, cache_hits, web_downloads = collect_72_trading_days(requested_dt)
    if all_df.empty:
        raise RuntimeError("沒有取得任何股票日線資料；請檢查 Yahoo Finance 連線或稍後重試。")

    available_dates = sorted(
        all_df.loc[all_df["日期"] <= requested_str, "日期"].dropna().unique().tolist(),
        reverse=True,
    )
    if not available_dates:
        raise RuntimeError(f"指定日期 {requested_str} 以前沒有可用的交易日資料。")
    if len(available_dates) < REQUIRED_TRADING_DAYS:
        raise RuntimeError(
            f"目前只取得 {len(available_dates)} 個交易日，未達要求的 {REQUIRED_TRADING_DAYS} 個交易日；"
            "為避免用不足 72 日的資料產生錯誤結果，本次不輸出報表。"
        )

    base_date_str = available_dates[0]
    selected_dates = set(available_dates[:REQUIRED_TRADING_DAYS])
    selected_df = all_df[all_df["日期"].isin(selected_dates)].copy()

    print(f"實際基準交易日：{base_date_str}")
    print(f"採用交易日數：{len(selected_dates)}")
    print(f"日線資料筆數：{len(selected_df)}")

    low_df, high_df = filter_72d_stocks(selected_df, base_date_str)
    export_web_assets(
        low_df=low_df,
        high_df=high_df,
        base_date_str=base_date_str,
        cache_hits=cache_hits,
        web_downloads=web_downloads,
    )

    print(f"72 日新低符合檔數：{len(low_df)}")
    print(f"72 日新高符合檔數：{len(high_df)}")
    print(f"網站資料與 Excel 已輸出至：{OUTPUT_DIR}")


if __name__ == "__main__":
    main()

