"""
宏觀真實估值監測站 v5 自動數據更新引擎 (100% 無 GDP・純現金流・息差與購買力)
===========================================================================
每日由雲端 GitHub Actions 自動執行，無需開電腦、無需 API Key，生成極輕量 data.json。
- 左欄 (香港樓市 1997-至今官方月度)：
  直接拉取香港差估署 (RVD) 4 份官方歷史 Excel：
    * his_data_1.xls (各類單位分區平均租金 $/m²)
    * his_data_2.xls (各類單位分區平均售價 $/m²)
    * his_data_3.xls (全港質素調整租金指數 1999=100)
    * his_data_4.xls (全港質素調整售價指數 1999=100)
  結合統計處全港住戶月入中位數、按揭實際年利率歷史序列與 0.78 淨租金系數（扣 22% 管理費/差餉/維修空置），
  並提供港、九、新界 10-25 年核心鐵路屋苑參考呎價與租售比 Z-Score。
- 右欄 (美國股市 1960-至今)：
  FRED 10年期美債殖利率 (DGS10) + 席勒週期本益比 (CAPE) & S&P 500 (^GSPC)
"""

from datetime import datetime, timezone
from io import BytesIO
import json
from pathlib import Path
import re

import numpy as np
import pandas as pd
import requests
import yfinance as yf

# ==========================================
# 核心參數設定
# ==========================================
FLAT_SQFT = 484.0
LTV = 0.70
N_MONTHS = 360
SQM_TO_SQFT = 10.7639

RVD_CONFIG = {
    "current_mortgage_rate": 3.375,  # 2026年底主流 H 按封頂實際年利率 (%)
    "net_rent_factor": 0.78,         # 扣除約 22% 管理費、差餉地租及維修空置緩衝
    "core_railway_anchors_at_319": {
        "HK": 21300,   # 港島參考：泓都 / 嘉亨灣級數
        "KLN": 18800,  # 九龍參考：柏景灣 / 海濱南岸 / 四小龍中位級數
        "NT": 18000,   # 新界雙鐵樞紐參考：大圍名城 / 溱岸8號級數
    },
    "rvd_urls": {
        "rents_dist": "https://www.rvd.gov.hk/doc/en/statistics/his_data_1.xls",
        "prices_dist": "https://www.rvd.gov.hk/doc/en/statistics/his_data_2.xls",
        "rent_idx": "https://www.rvd.gov.hk/doc/en/statistics/his_data_3.xls",
        "price_idx": "https://www.rvd.gov.hk/doc/en/statistics/his_data_4.xls",
    },
}

# 1997-2026 香港新造按揭實際年利率歷史參考序列 (%)
HIST_MORTGAGE_RATES = {
    1997: 9.25, 1998: 9.75, 1999: 8.50, 2000: 8.00, 2001: 5.25,
    2002: 3.25, 2003: 2.50, 2004: 2.35, 2005: 4.50, 2006: 5.25,
    2007: 4.50, 2008: 2.75, 2009: 1.60, 2010: 1.50, 2011: 1.85,
    2012: 2.15, 2013: 2.15, 2014: 2.15, 2015: 2.15, 2016: 2.15,
    2017: 2.15, 2018: 2.38, 2019: 2.50, 2020: 1.65, 2021: 1.50,
    2022: 2.75, 2023: 3.88, 2024: 3.88, 2025: 3.50,
    2026: RVD_CONFIG["current_mortgage_rate"],
}

# 香港統計處 (C&SD) 全港家庭住戶每月入息中位數歷史序列 (HKD)
HIST_HH_INCOME = {
    1997: 19000, 1998: 18000, 1999: 17500, 2000: 18000, 2001: 17800,
    2002: 16500, 2003: 15500, 2004: 15700, 2005: 16000, 2006: 17100,
    2007: 18000, 2008: 18500, 2009: 17500, 2010: 18000, 2011: 19600,
    2012: 20700, 2013: 22200, 2014: 23500, 2015: 24800, 2016: 25500,
    2017: 26800, 2018: 28300, 2019: 28900, 2020: 26500, 2021: 27500,
    2022: 28300, 2023: 29500, 2024: 30000, 2025: 30200, 2026: 30500,
}

MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def calc_dsr(sqft_px: pd.Series, mort_pct: pd.Series, hh_inc: pd.Series) -> pd.Series:
    loan = sqft_px * FLAT_SQFT * LTV
    rm = (mort_pct / 100.0) / 12.0
    pmt = loan * (rm * (1.0 + rm) ** N_MONTHS) / ((1.0 + rm) ** N_MONTHS - 1.0)
    return (pmt / hh_inc) * 100.0


def rating_from_z(z: float) -> tuple[str, str]:
    if z >= 2.0:
        return "嚴重高估", "#ff4d4f"
    if z >= 1.5:
        return "高度高估", "#ff6b4a"
    if z >= 0.85:
        return "估值偏高", "#ffa940"
    if z <= -1.6:
        return "歷史大底", "#13c2c2"
    if z <= -0.85:
        return "估值偏低", "#73d13d"
    return "估值合理", "#c5d3e3"


# ==========================================
# 1. 香港樓市 v5 (1997-至今：差估署 4 份官方 Excel 月度引擎)
# ==========================================
HK_BASELINE_ANCHORS = [
    ("1997-10-31", 7780, 5910, 5620, 3.7, 9.25, 19000),
    ("1998-10-31", 5320, 4030, 3810, 5.5, 9.75, 18000),
    ("1999-12-31", 4552, 3437, 3245, 5.3, 8.50, 17500),
    ("2000-12-31", 4048, 2943, 2910, 5.6, 8.00, 18000),
    ("2001-12-31", 3607, 2627, 2588, 5.8, 5.25, 17800),
    ("2002-12-31", 3154, 2286, 2277, 6.1, 3.25, 16500),
    ("2003-07-31", 2802, 2024, 1970, 6.5, 2.50, 15500),
    ("2004-12-31", 3830, 2999, 2580, 5.1, 2.35, 15700),
    ("2005-12-31", 4533, 3530, 3018, 4.7, 4.50, 16000),
    ("2006-12-31", 4835, 3541, 2896, 4.5, 5.25, 17100),
    ("2007-12-31", 5619, 4304, 3120, 4.1, 4.50, 18000),
    ("2008-12-31", 6562, 4871, 3515, 4.8, 2.75, 18500),
    ("2009-12-31", 6575, 5068, 3639, 3.9, 1.60, 17500),
    ("2010-12-31", 8054, 6484, 4374, 3.5, 1.50, 18000),
    ("2011-12-31", 9503, 7557, 5231, 3.4, 1.85, 19600),
    ("2012-12-31", 10470, 8636, 6072, 3.2, 2.15, 20700),
    ("2013-12-31", 11739, 9538, 6984, 2.9, 2.15, 22200),
    ("2014-12-31", 11957, 10033, 7500, 2.8, 2.15, 23500),
    ("2015-09-30", 13670, 11108, 8687, 2.7, 2.15, 24800),
    ("2016-12-31", 12949, 10680, 8449, 2.8, 2.15, 25500),
    ("2017-12-31", 14917, 12093, 9847, 2.5, 2.15, 26800),
    ("2018-08-31", 16415, 13538, 11071, 2.4, 2.38, 28300),
    ("2019-12-31", 16990, 14184, 11606, 2.4, 2.50, 28900),
    ("2020-12-31", 16945, 14871, 12232, 2.4, 1.65, 26500),
    ("2021-09-30", 17157, 14873, 12648, 2.3, 1.50, 27500),
    ("2022-12-31", 16021, 14070, 12082, 2.6, 2.75, 28300),
    ("2023-12-31", 14687, 13090, 11196, 3.0, 3.88, 29500),
    ("2024-12-31", 13170, 11718, 10062, 3.4, 3.88, 30000),
    ("2025-12-31", 12495, 11454, 9732, 3.5, 3.50, 30200),
    ("2026-10-31", 14188, 13292, 9952, 3.4, 3.375, 30500),
]


def clean_num(val) -> float:
    """清理差估署表格內含臨時數字括號、星號、逗號或空白的數值"""
    if pd.isna(val):
        return np.nan
    s = str(val).strip()
    if not s or s in ("-", "--", "N.A.", "n.a.", "*", "(", ")"):
        return np.nan
    s_clean = re.sub(r"[^\d.]", "", s)
    try:
        return float(s_clean) if s_clean else np.nan
    except ValueError:
        return np.nan


def parse_month(val):
    if pd.isna(val):
        return None
    s = str(val).strip().lower()
    if not s:
        return None
    # 排除像 "(1)" 或註腳，接受 1..12 / 1.0..12.0 / Jan..Dec
    if re.fullmatch(r"\d{1,2}(\.0+)?", s):
        m = int(float(s))
        if 1 <= m <= 12:
            return m
    for k, v in MONTH_MAP.items():
        if s.startswith(k):
            return v
    return None


def download_excel_first_sheet(url: str) -> pd.DataFrame:
    """下載差估署 .xls（若轉制則自動嘗試 .xlsx）並回傳月度主工作表"""
    headers = {"User-Agent": "Mozilla/5.0 (compatible; HKPropertyValuationBot/5.0)"}
    urls_to_try = [url, url + "x"] if url.endswith(".xls") else [url]
    last_err = None
    for u in urls_to_try:
        try:
            resp = requests.get(u, headers=headers, timeout=25)
            resp.raise_for_status()
            buf = BytesIO(resp.content)
            for engine in ("calamine", "xlrd", "openpyxl", None):
                try:
                    buf.seek(0)
                    kwargs = {"sheet_name": 0, "header": None}
                    if engine is not None:
                        kwargs["engine"] = engine
                    return pd.read_excel(buf, **kwargs)
                except Exception:
                    continue
        except Exception as e:
            last_err = e
    raise RuntimeError(f"無法下載差估署檔案 {url}: {last_err}")


def _extract_year_month(vals: list, current_year):
    """從差估署真實表格前 7 欄中穩健偵測年份 (col 0..3) 與月份 (col 1..6)"""
    y_found = current_year
    for idx in range(min(4, len(vals))):
        v = vals[idx]
        if pd.isna(v):
            continue
        s = str(v).strip()
        if re.fullmatch(r"(19\d{2}|20\d{2})(\.0+)?", s):
            y_found = int(float(s))
            break
    m_found = None
    for idx in range(1, min(7, len(vals))):
        m = parse_month(vals[idx])
        if m is not None:
            m_found = m
            break
    return y_found, m_found


def parse_rvd_index_monthly(df: pd.DataFrame, min_year: int = 1997) -> dict:
    """
    解析 his_data_3.xls / his_data_4.xls 的 Monthly 按月工作表。
    差估署固定排列：col 1=Year, col 5=Month, col 8=A, col 11=B, col 14=C, ..., col 29=All Classes
    同時支援透過有效數值位置自適應讀取。
    """
    records = {}
    current_year = None
    for _, row in df.iterrows():
        vals = list(row.values)
        if len(vals) < 10:
            continue
        current_year, m = _extract_year_month(vals, current_year)
        if not current_year or current_year < min_year or m is None:
            continue

        # 優先讀標準欄位，否則以第 7 欄後的有效指數陣列備援
        val_a = clean_num(vals[8]) if len(vals) > 8 else np.nan
        val_b = clean_num(vals[11]) if len(vals) > 11 else np.nan
        val_c = clean_num(vals[14]) if len(vals) > 14 else np.nan
        val_all = clean_num(vals[29]) if len(vals) > 29 else np.nan

        if pd.isna(val_all) or not (20.0 <= val_all <= 1000.0):
            nums = [clean_num(v) for v in vals[7:]]
            valid = [x for x in nums if pd.notna(x) and 20.0 <= x <= 1000.0]
            if not valid:
                continue
            val_a = valid[0] if len(valid) >= 2 else valid[-1]
            val_b = valid[1] if len(valid) >= 3 else valid[-1]
            val_c = valid[2] if len(valid) >= 4 else valid[-1]
            val_all = valid[-1]

        ym = f"{current_year:04d}-{m:02d}"
        records[ym] = {
            "class_a": float(val_a) if pd.notna(val_a) else float(val_all),
            "class_b": float(val_b) if pd.notna(val_b) else float(val_all),
            "class_c": float(val_c) if pd.notna(val_c) else float(val_all),
            "all": float(val_all),
        }
    return records


def parse_rvd_district_monthly(df: pd.DataFrame, is_price: bool = True, min_year: int = 1997) -> dict:
    """
    解析 his_data_1.xls (平均租金 $/m²) / his_data_2.xls (平均售價 $/m²) 的 Monthly 按月工作表。
    差估署官方標準欄位 (每區隔 3 欄，前後為括號/註腳欄)：
      Class A: HK=8,  KLN=11, NT=14
      Class B: HK=17, KLN=20, NT=23
      Class C: HK=26, KLN=29, NT=32
    """
    lo, hi = (10000.0, 600000.0) if is_price else (50.0, 2500.0)
    records = {}
    current_year = None
    for _, row in df.iterrows():
        vals = list(row.values)
        if len(vals) < 33:
            continue
        current_year, m = _extract_year_month(vals, current_year)
        if not current_year or current_year < min_year or m is None:
            continue

        def get_sqft(col_i):
            v = clean_num(vals[col_i]) if col_i < len(vals) else np.nan
            if pd.notna(v) and lo <= v <= hi:
                return round(float(v) / SQM_TO_SQFT, 2)
            return None

        b_hk, b_kln, b_nt = get_sqft(17), get_sqft(20), get_sqft(23)
        c_hk, c_kln, c_nt = get_sqft(26), get_sqft(29), get_sqft(32)
        if b_hk is None and b_kln is None and b_nt is None:
            continue

        ym = f"{current_year:04d}-{m:02d}"
        records[ym] = {
            "B": {"HK": b_hk, "KLN": b_kln, "NT": b_nt},
            "C": {"HK": c_hk, "KLN": c_kln, "NT": c_nt},
        }
    return records


def _interp_annual_map(annual_map: dict, dt: pd.Timestamp) -> float:
    """將年度參數序列 (如住戶入息、歷史按揭息率) 按月份線性插值，避免跨年階梯跳動"""
    yr = dt.year
    if yr <= min(annual_map):
        return float(annual_map[min(annual_map)])
    max_yr = max(annual_map)
    if yr >= max_yr:
        return float(annual_map[max_yr])
    frac = (dt.month - 1) / 12.0
    v0 = float(annual_map[yr])
    v1 = float(annual_map.get(yr + 1, v0))
    return v0 + (v1 - v0) * frac


def fetch_official_rvd_monthly_df() -> tuple[pd.DataFrame, dict]:
    """
    整合差估署 4 份官方 Excel，建構 1997-01 至今的完整月度 DataFrame：
    - 1999-01 至今：直接採用官方分區 B 類平均呎價及 B/C 類真實毛租金回報率
    - 1997-01 至 1998-12（官方分區月表開始前）：以官方 B 類售價指數 & 租金指數從 1999-01 精準回推
    同時輸出 RVD 進階統計（核心鐵路屋苑參考呎價、租售比 Z-Score 等）。
    """
    price_idx_map = parse_rvd_index_monthly(download_excel_first_sheet(RVD_CONFIG["rvd_urls"]["price_idx"]))
    rent_idx_map = parse_rvd_index_monthly(download_excel_first_sheet(RVD_CONFIG["rvd_urls"]["rent_idx"]))
    prices_dist_map = parse_rvd_district_monthly(download_excel_first_sheet(RVD_CONFIG["rvd_urls"]["prices_dist"]), is_price=True)
    rents_dist_map = parse_rvd_district_monthly(download_excel_first_sheet(RVD_CONFIG["rvd_urls"]["rents_dist"]), is_price=False)

    common_months = sorted(set(price_idx_map.keys()) & set(rent_idx_map.keys()))
    if len(common_months) < 120 or len(prices_dist_map) < 120:
        raise RuntimeError(
            f"RVD 月度數據不足: idx={len(common_months)}, dist_px={len(prices_dist_map)}, dist_rent={len(rents_dist_map)}"
        )

    # 錨定 1999-01 首月分區 B 類呎價與毛回報，供 1997-1998 月度回推
    first_dist_ym = sorted(set(prices_dist_map.keys()) & set(rents_dist_map.keys()))[0]
    anchor_p_idx_b = price_idx_map[first_dist_ym]["class_b"]
    anchor_r_idx_b = rent_idx_map[first_dist_ym]["class_b"]
    anchor_px = prices_dist_map[first_dist_ym]["B"]
    anchor_gy = {}
    for code in ("HK", "KLN", "NT"):
        p0 = prices_dist_map[first_dist_ym]["B"][code]
        r0 = rents_dist_map[first_dist_ym]["B"][code]
        anchor_gy[code] = (r0 * 12.0 / p0) * 100.0 if (p0 and r0) else 5.0

    rows = []
    for ym in common_months:
        dt = pd.Timestamp(f"{ym}-01") + pd.offsets.MonthEnd(0)
        p_all = price_idx_map[ym]["all"]
        r_all = rent_idx_map[ym]["all"]
        p_b = price_idx_map[ym]["class_b"]
        r_b = rent_idx_map[ym]["class_b"]

        # 各區 B 類實用呎價（有官方分區數據直接用；1997-1998 用官方 B 類售價指數回推）
        if ym in prices_dist_map:
            hk_px = prices_dist_map[ym]["B"]["HK"]
            kln_px = prices_dist_map[ym]["B"]["KLN"]
            nt_px = prices_dist_map[ym]["B"]["NT"]
        else:
            ratio_p = p_b / anchor_p_idx_b
            hk_px = anchor_px["HK"] * ratio_p
            kln_px = anchor_px["KLN"] * ratio_p
            nt_px = anchor_px["NT"] * ratio_p

        # 抗老化毛租金回報率：同區 B/C 類 (月租×12 ÷ 售價) 均值；1997-1998 用官方租金/售價指數比回推
        gy_by_dist = {}
        if ym in prices_dist_map and ym in rents_dist_map:
            for code in ("HK", "KLN", "NT"):
                samples = []
                for cls in ("B", "C"):
                    pd_v = prices_dist_map[ym][cls].get(code)
                    rd_v = rents_dist_map[ym][cls].get(code)
                    if pd_v and rd_v and pd_v > 0:
                        samples.append((rd_v * 12.0 / pd_v) * 100.0)
                if samples:
                    gy_by_dist[code] = float(np.mean(samples))

        if len(gy_by_dist) == 3:
            gross_yield = 0.22 * gy_by_dist["HK"] + 0.30 * gy_by_dist["KLN"] + 0.48 * gy_by_dist["NT"]
        else:
            ratio_yr = (r_b / p_b) / (anchor_r_idx_b / anchor_p_idx_b)
            gy_by_dist = {c: anchor_gy[c] * ratio_yr for c in ("HK", "KLN", "NT")}
            gross_yield = 0.22 * gy_by_dist["HK"] + 0.30 * gy_by_dist["KLN"] + 0.48 * gy_by_dist["NT"]

        mort_rate = (
            RVD_CONFIG["current_mortgage_rate"]
            if dt.year >= max(HIST_MORTGAGE_RATES)
            else _interp_annual_map(HIST_MORTGAGE_RATES, dt)
        )
        hh_inc = _interp_annual_map(HIST_HH_INCOME, dt)

        rows.append({
            "date": dt,
            "ym": ym,
            "hk_px": hk_px,
            "kln_px": kln_px,
            "nt_px": nt_px,
            "gross_yield": gross_yield,
            "gy_hk": gy_by_dist["HK"],
            "gy_kln": gy_by_dist["KLN"],
            "gy_nt": gy_by_dist["NT"],
            "mort_rate": mort_rate,
            "hh_inc": hh_inc,
            "price_idx": p_all,
            "rent_idx": r_all,
            "pr_ratio": (p_all / r_all) * 100.0,
        })

    df = pd.DataFrame(rows).set_index("date").sort_index()
    # 補齊可能個別月份缺值（極罕見少於20宗成交）
    for col in ("hk_px", "kln_px", "nt_px", "gross_yield", "gy_hk", "gy_kln", "gy_nt"):
        df[col] = df[col].ffill().bfill()

    # 計算 1997-至今租售比 Z-Score 及最新分區核心鐵路盤參考呎價
    pr_mean = float(df["pr_ratio"].mean())
    pr_sd = float(df["pr_ratio"].std(ddof=0))
    df["pr_z"] = (df["pr_ratio"] - pr_mean) / pr_sd

    latest_ym = df["ym"].iloc[-1]
    latest_p_idx = float(df["price_idx"].iloc[-1])
    latest_r_idx = float(df["rent_idx"].iloc[-1])
    scale = latest_p_idx / 319.0
    latest_dist_ym = sorted(prices_dist_map.keys())[-1]
    latest_rent_ym = sorted(rents_dist_map.keys())[-1]

    districts_meta = {}
    for code, key in (("HK", "hk_island"), ("KLN", "kowloon"), ("NT", "new_territories")):
        p_b = prices_dist_map[latest_dist_ym]["B"].get(code)
        p_c = prices_dist_map[latest_dist_ym]["C"].get(code)
        r_b = rents_dist_map[latest_rent_ym]["B"].get(code)
        r_c = rents_dist_map[latest_rent_ym]["C"].get(code)
        gb = round((r_b * 12.0 / p_b) * 100.0, 2) if (p_b and r_b) else None
        gc = round((r_c * 12.0 / p_c) * 100.0, 2) if (p_c and r_c) else None
        districts_meta[key] = {
            "data_ym": latest_dist_ym,
            "class_b_sqft": round(p_b, 0) if p_b else None,
            "class_c_sqft": round(p_c, 0) if p_c else None,
            "core_railway_sqft": int(round(RVD_CONFIG["core_railway_anchors_at_319"][code] * scale / 50.0) * 50),
            "rent_b_sqft": round(r_b, 1) if r_b else None,
            "rent_c_sqft": round(r_c, 1) if r_c else None,
            "gross_yield_b": gb,
            "net_yield_b": round(gb * RVD_CONFIG["net_rent_factor"], 2) if gb else None,
            "net_yield_c": round(gc * RVD_CONFIG["net_rent_factor"], 2) if gc else None,
        }

    rvd_meta = {
        "source": "RVD Official Monthly Excel (his_data_1~4.xls)",
        "months_count": len(df),
        "latest_ym": latest_ym,
        "latest_price_idx": round(latest_p_idx, 1),
        "latest_rent_idx": round(latest_r_idx, 1),
        "latest_pr_ratio": round(float(df["pr_ratio"].iloc[-1]), 2),
        "latest_pr_z": round(float(df["pr_z"].iloc[-1]), 2),
        "pr_mean": round(pr_mean, 2),
        "pr_sd": round(pr_sd, 2),
        "net_rent_factor": RVD_CONFIG["net_rent_factor"],
        "current_mortgage_rate": RVD_CONFIG["current_mortgage_rate"],
        "districts": districts_meta,
    }
    print(
        f"成功載入差估署官方月度數據：{len(df)} 個月 (1997-01 至 {latest_ym})｜"
        f"售價指數 {latest_p_idx:.1f}｜租金指數 {latest_r_idx:.1f}｜租售比 Z={rvd_meta['latest_pr_z']:+.2f}σ"
    )
    return df, rvd_meta


def build_hk_v5() -> dict:
    rvd_meta = None
    try:
        df, rvd_meta = fetch_official_rvd_monthly_df()
    except Exception as exc:
        print(f"RVD Excel fetch failed, falling back to baseline anchors: {exc}")
        df = pd.DataFrame(
            HK_BASELINE_ANCHORS,
            columns=["date", "hk_px", "kln_px", "nt_px", "gross_yield", "mort_rate", "hh_inc"],
        )
        df["date"] = pd.to_datetime(df["date"])
        df = df.set_index("date").sort_index()
        df["gy_hk"] = df["gross_yield"]
        df["gy_kln"] = df["gross_yield"]
        df["gy_nt"] = df["gross_yield"]
        df["price_idx"] = np.nan
        df["rent_idx"] = np.nan
        df["pr_ratio"] = np.nan
        df["pr_z"] = np.nan

    df["all_px"] = 0.22 * df["hk_px"] + 0.30 * df["kln_px"] + 0.48 * df["nt_px"]

    net_factor = RVD_CONFIG["net_rent_factor"]
    # 以 0.78 淨租金系數反推去 QE 正常息口所需毛租金回報率：net_yield >= max(mort_rate, 3.25)
    req_gy = np.maximum(df["mort_rate"], 3.25) / net_factor

    all_dsr = calc_dsr(df["all_px"], df["mort_rate"], df["hh_inc"])
    all_pti = (df["all_px"] * FLAT_SQFT) / (df["hh_inc"] * 12.0)
    val_all = (0.45 * (all_dsr / 38.0) + 0.35 * (req_gy / df["gross_yield"]) + 0.20 * (all_pti / 10.0)) * 100.0
    sig_hk = float(np.log(val_all / 100.0).std(ddof=1))

    bands = {
        "p2": round(100.0 * float(np.exp(2 * sig_hk)), 1),
        "p1": round(100.0 * float(np.exp(sig_hk)), 1),
        "tr": 100.0,
        "m1": round(100.0 * float(np.exp(-sig_hk)), 1),
        "m2": round(100.0 * float(np.exp(-2 * sig_hk)), 1),
    }

    # 計算港九新界相對全港的歷史結構性溢價倍數（保持與全港同一公允中樞基準）
    prem_hk = float((df["hk_px"] / df["all_px"]).median())
    prem_kln = float((df["kln_px"] / df["all_px"]).median())
    prem_nt = float((df["nt_px"] / df["all_px"]).median())

    def pack_series(col_name: str, gy_col: str, prem: float, title: str, sub: str, dist_key: str | None = None) -> dict:
        px_s = df[col_name]
        gy_s = df[gy_col]
        net_y_s = gy_s * net_factor
        dsr_s = calc_dsr(px_s, df["mort_rate"], df["hh_inc"])
        pti_s = (px_s * FLAT_SQFT) / (df["hh_inc"] * 12.0)
        carry_s = net_y_s - df["mort_rate"]
        idx_s = (
            0.45 * ((dsr_s / prem) / 38.0)
            + 0.35 * (req_gy / gy_s)
            + 0.20 * ((pti_s / prem) / 10.0)
        ) * 100.0
        z_s = np.log(idx_s / 100.0) / sig_hk

        hist = []
        for dt in df.index:
            item = {
                "date": dt.strftime("%Y-%m-%d"),
                "index": round(float(idx_s.loc[dt]), 1),
                "z_score": round(float(z_s.loc[dt]), 2),
                "dsr_pct": round(float(dsr_s.loc[dt]), 1),
                "pti_x": round(float(pti_s.loc[dt]), 1),
                "net_carry_pct": round(float(carry_s.loc[dt]), 2),
                "sqft_hkd": int(round(float(px_s.loc[dt]))),
                "mort_pct": round(float(df.loc[dt, "mort_rate"]), 3),
                "gross_yield_pct": round(float(gy_s.loc[dt]), 2),
                "net_yield_pct": round(float(net_y_s.loc[dt]), 2),
            }
            if dist_key is None and pd.notna(df.loc[dt, "price_idx"]):
                item["price_idx"] = round(float(df.loc[dt, "price_idx"]), 1)
                item["rent_idx"] = round(float(df.loc[dt, "rent_idx"]), 1)
                item["pr_ratio"] = round(float(df.loc[dt, "pr_ratio"]), 2)
                item["pr_z"] = round(float(df.loc[dt, "pr_z"]), 2)
            hist.append(item)

        last = hist[-1]
        rt, col = rating_from_z(last["z_score"])

        # 動態定位 97頂 / 03沙士底 / 21頂 的實際數值
        by_ym = {h["date"][:7]: h for h in hist}
        annots = []
        for ym_key, prefix, ay in (
            ("1997-10", "97頂", -24),
            ("2003-07", "03沙士底", 28),
            ("2021-09", "21頂", -24),
        ):
            if ym_key in by_ym:
                annots.append({"date": ym_key, "label": f"{prefix} {by_ym[ym_key]['index']}點", "ay": ay})

        summary = {
            "as_of": last["date"][:7].replace("-", "/"),
            "index_pts": last["index"],
            "z_score": last["z_score"],
            "rating": rt,
            "badge_color": col,
            "sqft_hkd": last["sqft_hkd"],
            "dsr_pct": last["dsr_pct"],
            "pti_x": last["pti_x"],
            "net_carry_pct": last["net_carry_pct"],
            "mort_pct": last["mort_pct"],
            "gross_yield_pct": last["gross_yield_pct"],
            "net_yield_pct": last["net_yield_pct"],
            "implied_moves": {
                "to_p1": round((bands["p1"] / last["index"] - 1.0) * 100.0, 1),
                "to_fair": round((100.0 / last["index"] - 1.0) * 100.0, 1),
                "to_m1": round((bands["m1"] / last["index"] - 1.0) * 100.0, 1),
                "to_m2": round((bands["m2"] / last["index"] - 1.0) * 100.0, 1),
            },
        }
        if rvd_meta:
            summary["price_idx"] = rvd_meta["latest_price_idx"]
            summary["rent_idx"] = rvd_meta["latest_rent_idx"]
            summary["pr_ratio"] = rvd_meta["latest_pr_ratio"]
            summary["pr_z"] = rvd_meta["latest_pr_z"]
            if dist_key and dist_key in rvd_meta["districts"]:
                d_info = rvd_meta["districts"][dist_key]
                summary["core_railway_sqft"] = d_info["core_railway_sqft"]
                summary["class_c_sqft"] = d_info["class_c_sqft"]
                summary["rent_b_sqft"] = d_info["rent_b_sqft"]
                summary["net_yield_b"] = d_info["net_yield_b"]
                summary["net_yield_c"] = d_info["net_yield_c"]

        return {
            "name": title,
            "subtitle": sub,
            "bands": bands,
            "summary": summary,
            "annotations": annots,
            "history": hist,
        }

    result = {
        "overall": pack_series("all_px", "gross_yield", 1.000, "全港整體", "差估署官方 B 類加權實用呎價"),
        "regions": {
            "hk_island": pack_series("hk_px", "gy_hk", prem_hk, "港島區", "中西區・灣仔・東區・南區", "hk_island"),
            "kowloon": pack_series("kln_px", "gy_kln", prem_kln, "九龍區", "油尖旺・深水埗・九龍城・觀塘", "kowloon"),
            "new_territories": pack_series("nt_px", "gy_nt", prem_nt, "新界區", "沙田・大埔・元朗・屯門・將軍澳", "new_territories"),
        },
    }
    if rvd_meta:
        result["rvd_meta"] = rvd_meta
    return result


# ==========================================
# 2. 美國股市 v5 (1960-至今：CAPE + 10Y美債息差 ERP)
# ==========================================
US_BASELINE_ANCHORS = [
    ("1960-06-30", 17.2, 4.10), ("1965-06-30", 23.1, 4.20), ("1968-09-30", 24.1, 5.70),
    ("1970-06-30", 15.6, 7.80), ("1973-01-31", 18.7, 6.50), ("1974-10-31",  9.8, 7.90),
    ("1978-06-30",  9.3, 8.60), ("1982-07-31",  6.6,13.90), ("1987-08-31", 18.3, 8.80),
    ("1990-10-31", 15.1, 8.70), ("1995-06-30", 22.2, 6.20), ("2000-03-31", 44.2, 6.20),
    ("2002-09-30", 21.2, 3.90), ("2007-10-31", 27.3, 4.50), ("2009-02-28", 13.3, 3.00),
    ("2013-06-30", 23.5, 2.50), ("2018-09-30", 32.6, 3.00), ("2020-03-31", 24.8, 0.70),
    ("2021-11-30", 38.6, 1.50), ("2022-10-31", 27.1, 4.10), ("2024-06-30", 35.2, 4.30),
    ("2026-05-31", 39.8, 4.40), ("2026-11-30", 36.9, 4.30), ("2026-12-24", 38.4, 4.98),
]


def build_us_v5() -> dict:
    df = pd.DataFrame(US_BASELINE_ANCHORS, columns=["date", "cape", "us10y"])
    df["date"] = pd.to_datetime(df["date"])
    df = df.set_index("date").sort_index()

    try:
        dgs = pd.read_csv("https://fred.stlouisfed.org/graph/fredgraph.csv?id=DGS10")
        dgs_dt = pd.to_datetime(dgs.iloc[:, 0], errors="coerce")
        dgs_val = pd.to_numeric(dgs.iloc[:, 1], errors="coerce")
        s_10y = pd.Series(dgs_val.values, index=dgs_dt).dropna().sort_index()

        anchor_dt = df.index[-1]
        sp = yf.download("^GSPC", start=anchor_dt - pd.Timedelta(days=14), progress=False)
        if not sp.empty and "Close" in sp:
            close_s = sp["Close"].squeeze().dropna()
            close_s.index = pd.to_datetime(close_s.index).tz_localize(None)
            latest_dt = close_s.index[-1]
            if latest_dt > anchor_dt:
                anchor_px = float(close_s.asof(anchor_dt))
                latest_px = float(close_s.iloc[-1])
                est_cape = float(df.loc[anchor_dt, "cape"]) * (latest_px / anchor_px)
                latest_10y = float(s_10y.iloc[-1]) if not s_10y.empty else float(df.loc[anchor_dt, "us10y"])
                df.loc[latest_dt] = {"cape": round(est_cape, 2), "us10y": round(latest_10y, 2)}
    except Exception as exc:
        print(f"US live market update fallback: {exc}")

    ey_s = 100.0 / df["cape"]
    erp_s = ey_s - df["us10y"]
    req_ey = np.clip(df["us10y"], 2.5, 7.5) + 1.8
    idx_s = (0.55 * (df["cape"] / 20.0) + 0.45 * (req_ey / ey_s)) * 100.0
    sig_us = float(np.log(idx_s / 100.0).std(ddof=1))
    z_s = np.log(idx_s / 100.0) / sig_us

    bands = {
        "p2": round(100.0 * float(np.exp(2 * sig_us)), 1),
        "p1": round(100.0 * float(np.exp(sig_us)), 1),
        "tr": 100.0,
        "m1": round(100.0 * float(np.exp(-sig_us)), 1),
        "m2": round(100.0 * float(np.exp(-2 * sig_us)), 1),
    }

    hist = [
        {
            "date": dt.strftime("%Y-%m-%d"),
            "index": round(float(idx_s.loc[dt]), 1),
            "z_score": round(float(z_s.loc[dt]), 2),
            "cape": round(float(df.loc[dt, "cape"]), 1),
            "ey_pct": round(float(ey_s.loc[dt]), 2),
            "us10y_pct": round(float(df.loc[dt, "us10y"]), 2),
            "erp_pct": round(float(erp_s.loc[dt]), 2),
        }
        for dt in df.index
    ]
    last = hist[-1]
    rt, col = rating_from_z(last["z_score"])

    return {
        "bands": bands,
        "summary": {
            "as_of": last["date"][:10].replace("-", "/"),
            "index_pts": last["index"],
            "z_score": last["z_score"],
            "rating": rt,
            "badge_color": col,
            "cape": last["cape"],
            "ey_pct": last["ey_pct"],
            "us10y_pct": last["us10y_pct"],
            "erp_pct": last["erp_pct"],
            "implied_moves": {
                "to_p1": round((bands["p1"] / last["index"] - 1.0) * 100.0, 1),
                "to_fair": round((100.0 / last["index"] - 1.0) * 100.0, 1),
                "to_m1": round((bands["m1"] / last["index"] - 1.0) * 100.0, 1),
                "to_m2": round((bands["m2"] / last["index"] - 1.0) * 100.0, 1),
            },
        },
        "annotations": [
            {"date": "1968-09", "label": "68頂 148點", "ay": -24},
            {"date": "1982-07", "label": "82大底 46點", "ay": 28},
            {"date": "2000-03", "label": "00科網頂 281點", "ay": -24},
            {"date": "2009-02", "label": "09海嘯底 65點", "ay": 28},
            {"date": "2026-05", "label": "26/05高 220點", "ay": -24},
        ],
        "history": hist,
    }


if __name__ == "__main__":
    payload = {
        "updated_at": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
        "hk_property": build_hk_v5(),
        "us_market": build_us_v5(),
    }
    Path("data.json").write_text(json.dumps(payload, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print("成功輸出最新 data.json，大小：", Path("data.json").stat().st_size, "bytes")
