# -*- coding: utf-8 -*-
import os
import sys
import json
import time
import warnings
from datetime import datetime, timedelta, timezone

import requests
import pandas as pd
import yfinance as yf
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.path.join(BASE_DIR, "stock_cache")
OUTPUT_DIR = os.path.join(BASE_DIR, "docs")

RESULT_LOW_SHEET = "篩選結果_72日最低"
RESULT_HIGH_SHEET = "篩選結果_72日最高"
REQUIRED_TRADING_DAYS = 72

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
}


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
    """從證交所/櫃買中心 OpenAPI 取得上市與上櫃普通股清單（若連線受限則自動啟用備援清單）"""
    stocks = []
    sources = [
        ("https://twse.com.tw", "上市", ".TW"),
        ("https://tpex.org.tw", "上櫃", ".TWO"),
    ]
    for url, market, suffix in sources:
        try:
            resp = requests.get(url, headers=HEADERS, timeout=15)
            if resp.status_code == 200 and resp.text.strip().startswith("["):
                for item in resp.json():
                    code = str(item.get("Code") or item.get("SecuritiesCompanyCode") or "").strip()
                    name = str(item.get("Name") or item.get("CompanyName") or "").strip()
                    if is_common_stock(code) and name:
                        stocks.append({
                            "code": code,
                            "name": name,
                            "market": market,
                            "ticker": f"{code}{suffix}"
                        })
        except Exception as e:
            print(f"[{market}清單提示] {e}")

    # 備援：若 OpenAPI 暫時無法連線，改從 GitHub 開源台股清單獲取完整代號與股名
    if not stocks:
        print("改用開源台股基本資料清單...")
        backup_url = "https://githubusercontent.com"
        resp = requests.get(backup_url, timeout=15)
        for code, info in resp.json().items():
            if is_common_stock(code):
                mkt = info.get("market", "")
                if mkt in ("上市", "twse"):
                    stocks.append({"code": code, "name": info.get("name", code), "market": "上市", "ticker": f"{code}.TW"})
                elif mkt in ("上櫃", "tpex"):
                    stocks.append({"code": code, "name": info.get("name", code), "market": "上櫃", "ticker": f"{code}.TWO"})
    return stocks


def collect_72_trading_days(base_dt: datetime) -> tuple[pd.DataFrame, int, int]:
    """使用 Yahoo 財經批次下載近 130 天歷史股價並截取滿 72 個交易日"""
    stocks = fetch_stock_list()
    print(f"成功取得 {len(stocks)} 檔上市/上櫃普通股清單，開始透過 Yahoo 財經下載歷史股價...")

    if not stocks:
        return pd.DataFrame(), 0, 0

    ticker_map = {s["ticker"]: s for s in stocks}
    tickers = list(ticker_map.keys())

    start_dt = base_dt - timedelta(days=140)
    end_dt = base_dt + timedelta(days=1)
    start_str = start_dt.strftime("%Y-%m-%d")
    end_str = end_dt.strftime("%Y-%m-%d")

    records = []
    batch_size = 200  # 分批下載避免單次請求過大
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
                continue

            for t in batch:
                if t not in df_batch.columns.get_level_values(0):
                    continue
                sub = df_batch[t].dropna(subset=["Close", "Open", "High", "Low"])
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
            print(f"  [批次下載提示] {e}")
        time.sleep(0.5)

    if not records:
        return pd.DataFrame(), 0, 0

    full_df = pd.DataFrame(records)
    # 僅保留 <= 基準日 的最近 72 個交易日
    base_str = base_dt.strftime("%Y-%m-%d")
    full_df = full_df[full_df["日期"] <= base_str]
    all_dates = sorted(full_df["日期"].unique(), reverse=True)[:REQUIRED_TRADING_DAYS]
    selected_df = full_df[full_df["日期"].isin(all_dates)].copy()

    print(f"整理完成：共截取 {len(all_dates)} 個交易日，總計 {len(selected_df)} 筆日線資料。")
    return selected_df, 0, len(all_dates)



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

    ws.merge_cells("A1:I1")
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
    ws.merge_cells("H2:I2")
    ws["H2"] = now_str
    ws.row_dimensions[2].height = 22
    for col_idx in range(1, 10):
        c = ws.cell(row=2, column=col_idx)
        c.font = font_meta
        c.fill = fill_meta
        c.alignment = align_center

    ws.merge_cells("A3:I3")
    ws["A3"] = cond_desc
    ws["A3"].font = font_cond
    ws["A3"].alignment = align_left
    ws.row_dimensions[3].height = 20

    headers = ["基準日", "市場別", "股號", "股名", "開盤價", "最高價", "最低價", "收盤價", "成交量(張)"]
    ws.row_dimensions[4].height = 26
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell

    ws.freeze_panes = "A5"

    if result_df.empty:
        ws.merge_cells("A5:I5")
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

    col_widths = {1: 13, 2: 9, 3: 9, 4: 13, 5: 10, 6: 10, 7: 10, 8: 10, 9: 13}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    col_widths = {1: 13, 2: 9, 3: 9, 4: 13, 5: 10, 6: 10, 7: 10, 8: 10, 9: 13}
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
            })
        return items

    payload = {
        "base_date": base_date_str,
        "updated_at": get_taiwan_now().strftime("%Y-%m-%d %H:%M:%S"),
        "excel_file": excel_filename,
        "low_stocks": df_to_records(low_df),
        "high_stocks": df_to_records(high_df),
    }

    json_path = os.path.join(OUTPUT_DIR, "latest.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def main():
    base_dt = resolve_target_date()
    base_date_str = base_dt.strftime("%Y-%m-%d")
    print(f"開始執行台股 72 日篩選 (FinMind API)，基準日：{base_date_str}")

    all_df, cache_hits, web_downloads = collect_72_trading_days(base_dt)
    if all_df.empty:
        print("錯誤：未能取得交易資料，請檢查 Token 或日期是否為交易日。")
        sys.exit(1)

    low_df, high_df = filter_72d_stocks(all_df, base_date_str)
    export_web_assets(low_df, high_df, base_date_str, cache_hits, web_downloads)
    print(f"更新完成！72日最低：{len(low_df)} 檔 / 72日最高：{len(high_df)} 檔")


if __name__ == "__main__":
    main()
