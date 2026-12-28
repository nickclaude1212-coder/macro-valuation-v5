import json
import os
import re
from datetime import datetime
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
import requests

# ==========================================
# 核心參數設定（可按市況微調）
# ==========================================
CONFIG = {
    "current_mortgage_rate": 3.375,  # 2026年底主流H按封頂實際年利率 (%)
    "net_rent_factor": 0.78,         # 扣除約22%管理費、差餉地租及維修空置緩衝
    "sqm_to_sqft": 10.7639,          # 標準平方米轉平方呎系數
    # 當差估署售價指數 = 319.0 時，10-25年核心鐵路屋苑籃子參考呎價錨點（隨質素調整指數自動縮放）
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

# 1997-2026 香港新造按揭實際年利率歷史近似參考序列 (%)，用於計算跨周期利差標準差
HIST_MORTGAGE_RATES = {
    1997: 9.25, 1998: 9.75, 1999: 8.50, 2000: 8.00, 2001: 5.25,
    2002: 3.25, 2003: 2.50, 2004: 2.35, 2005: 4.50, 2006: 5.25,
    2007: 4.50, 2008: 2.75, 2009: 1.60, 2010: 1.50, 2011: 1.85,
    2012: 2.15, 2013: 2.15, 2014: 2.15, 2015: 2.15, 2016: 2.15,
    2017: 2.15, 2018: 2.38, 2019: 2.50, 2020: 1.65, 2021: 1.50,
    2022: 2.75, 2023: 3.88, 2024: 3.88, 2025: 3.50, 2026: CONFIG["current_mortgage_rate"],
}

MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def clean_num(val):
    """清理差估署表格內含臨時數字括號 (319.0)、星號、逗號或空白的數值"""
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
    if re.fullmatch(r"\d{1,2}(\.0+)?", s):
        m = int(float(s))
        if 1 <= m <= 12:
            return m
    for k, v in MONTH_MAP.items():
        if s.startswith(k):
            return v
    return None


def download_excel_sheets(url):
    """下載差估署 .xls（若轉制則自動嘗試 .xlsx），優先使用 calamine 並回傳工作表"""
    headers = {"User-Agent": "Mozilla/5.0 (compatible; HKPropertyValuationBot/2.1)"}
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
                    kwargs = {"sheet_name": None, "header": None}
                    if engine is not None:
                        kwargs["engine"] = engine
                    return pd.read_excel(buf, **kwargs)
                except Exception as eng_err:
                    last_err = eng_err
        except Exception as e:
            last_err = e
    raise RuntimeError(f"無法下載差估署檔案 {url}: {last_err}")


def _extract_year_month(vals, current_year):
    """
    從差估署官方 Excel 前 7 欄偵測年份與月份：
    實測 his_data_1~4.xls 的 Monthly 按月表為 col 1 = Year（僅1月填值）、col 5 = Month (1.0~12.0)。
    同時相容 col 0 = Year、col 1 = Month 的簡化格式。
    """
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


def extract_monthly_index_series(sheets, min_year=1997):
    """
    從 his_data_3 (租金指數) 或 his_data_4 (售價指數) 提取 1997 年至今每月『所有類別 (All Classes)』
    質素調整指數。官方固定欄位：col 8=A, col 11=B, col 14=C, ..., col 29=All Classes。
    """
    best_records = {}
    for sname, df in sheets.items():
        # 優先選擇月度工作表（排除 Quarterly / Annual 避免雜訊）
        sname_l = str(sname).lower()
        if "quarter" in sname_l or "annual" in sname_l:
            continue
        current_year = None
        records = {}
        for _, row in df.iterrows():
            vals = list(row.values)
            if len(vals) < 10:
                continue
            current_year, m_cand = _extract_year_month(vals, current_year)
            if not current_year or current_year < min_year or not m_cand:
                continue

            val_a = clean_num(vals[8]) if len(vals) > 8 else np.nan
            val_b = clean_num(vals[11]) if len(vals) > 11 else np.nan
            val_c = clean_num(vals[14]) if len(vals) > 14 else np.nan
            val_all = clean_num(vals[29]) if len(vals) > 29 else np.nan

            if pd.isna(val_all) or not (20.0 <= val_all <= 1000.0):
                nums = [clean_num(v) for v in vals[7:]]
                valid_nums = [x for x in nums if pd.notna(x) and 20.0 <= x <= 1000.0]
                if not valid_nums:
                    continue
                val_a = valid_nums[0] if len(valid_nums) >= 2 else valid_nums[-1]
                val_b = valid_nums[1] if len(valid_nums) >= 3 else valid_nums[-1]
                val_c = valid_nums[2] if len(valid_nums) >= 4 else valid_nums[-1]
                val_all = valid_nums[-1]

            ym = f"{current_year:04d}-{m_cand:02d}"
            records[ym] = {
                "class_a": float(val_a) if pd.notna(val_a) else float(val_all),
                "class_b": float(val_b) if pd.notna(val_b) else float(val_all),
                "class_c": float(val_c) if pd.notna(val_c) else float(val_all),
                "all": float(val_all),
            }
        if len(records) > len(best_records):
            best_records = records
    return best_records


def extract_district_table(sheets, is_price=True, min_year=1997):
    """
    從 his_data_2 (售價 $/m²) 或 his_data_1 (月租 $/m²) 提取港、九、新界 B類及 C類月度數據。
    實測差估署 Monthly 按月工作表欄位（每區隔 3 欄，前後為括號/註腳欄）：
      Class A (<40 m²):       HK=col 8,  KLN=col 11, NT=col 14
      Class B (40–69.9 m²):   HK=col 17, KLN=col 20, NT=col 23
      Class C (70–99.9 m²):   HK=col 26, KLN=col 29, NT=col 32
    """
    lo, hi = (10000.0, 600000.0) if is_price else (50.0, 2500.0)
    f = CONFIG["sqm_to_sqft"]
    best_records = {}

    for sname, df in sheets.items():
        sname_l = str(sname).lower()
        if "quarter" in sname_l or "annual" in sname_l:
            continue
        current_year = None
        records = {}
        for _, row in df.iterrows():
            vals = list(row.values)
            if len(vals) < 33:
                continue
            current_year, m_cand = _extract_year_month(vals, current_year)
            if not current_year or current_year < min_year or not m_cand:
                continue

            def read_sqft(col_idx):
                v = clean_num(vals[col_idx]) if col_idx < len(vals) else np.nan
                if pd.notna(v) and lo <= v <= hi:
                    return round(float(v) / f, 1)
                return None

            b_hk, b_kln, b_nt = read_sqft(17), read_sqft(20), read_sqft(23)
            c_hk, c_kln, c_nt = read_sqft(26), read_sqft(29), read_sqft(32)
            if b_hk is None and b_kln is None and b_nt is None:
                continue

            ym = f"{current_year:04d}-{m_cand:02d}"
            records[ym] = {
                "B": {"HK": b_hk, "KLN": b_kln, "NT": b_nt},
                "C": {"HK": c_hk, "KLN": c_kln, "NT": c_nt},
            }
        if len(records) > len(best_records):
            best_records = records
    return best_records


def build_market_payload():
    print("正在從差估署 (RVD) 下載 1997 至今 4 份官方 Excel 數據...")
    price_idx_map = extract_monthly_index_series(download_excel_sheets(CONFIG["rvd_urls"]["price_idx"]))
    rent_idx_map = extract_monthly_index_series(download_excel_sheets(CONFIG["rvd_urls"]["rent_idx"]))
    prices_dist_map = extract_district_table(download_excel_sheets(CONFIG["rvd_urls"]["prices_dist"]), is_price=True)
    rents_dist_map = extract_district_table(download_excel_sheets(CONFIG["rvd_urls"]["rents_dist"]), is_price=False)

    common_months = sorted(set(price_idx_map.keys()) & set(rent_idx_map.keys()))
    if len(common_months) < 120:
        raise RuntimeError(f"解析到的有效月份不足 ({len(common_months)} 個月)，請檢查差估署表格格式。")

    # 計算 1999-01 首個官方分區月表真實毛回報，供 1997-01 至 1998-12 無縫銜接回推（避免跨年跳變）
    first_dist_ym = sorted(set(prices_dist_map.keys()) & set(rents_dist_map.keys()))[0]
    anchor_samples = []
    for cls in ("B", "C"):
        for dist in ("HK", "KLN", "NT"):
            p0 = prices_dist_map[first_dist_ym][cls].get(dist)
            r0 = rents_dist_map[first_dist_ym][cls].get(dist)
            if p0 and r0 and p0 > 0:
                anchor_samples.append((r0 * 12.0 / p0) * 100.0)
    anchor_gy_99 = float(np.mean(anchor_samples))
    anchor_pr_99 = price_idx_map[first_dist_ym]["all"] / rent_idx_map[first_dist_ym]["all"]

    # 基準歸一化：以 1997-01 為 100 方便視覺化比較價租剪刀差，同時計算質素調整租售比
    base_ym = common_months[0]
    p_base = price_idx_map[base_ym]["all"]
    r_base = rent_idx_map[base_ym]["all"]

    series = []
    for ym in common_months:
        year = int(ym[:4])
        p_val = price_idx_map[ym]["all"]
        r_val = rent_idx_map[ym]["all"]
        pr_ratio = (p_val / r_val) * 100.0

        # 利用分區同類別 (B類及C類均值) 租金÷售價 計算抗老化毛回報率；1997-1998 用官方租金/售價指數比無縫回推
        gross_yield = None
        if ym in prices_dist_map and ym in rents_dist_map:
            y_samples = []
            for cls in ("B", "C"):
                for dist in ("HK", "KLN", "NT"):
                    p_d = prices_dist_map[ym][cls].get(dist)
                    r_d = rents_dist_map[ym][cls].get(dist)
                    if p_d and r_d and p_d > 0:
                        y_samples.append((r_d * 12.0 / p_d) * 100.0)
            if y_samples:
                gross_yield = float(np.mean(y_samples))

        if gross_yield is None:
            gross_yield = anchor_gy_99 * anchor_pr_99 / (p_val / r_val)

        net_yield = gross_yield * CONFIG["net_rent_factor"]
        mort_rate = HIST_MORTGAGE_RATES.get(year, CONFIG["current_mortgage_rate"])
        if year >= max(HIST_MORTGAGE_RATES):
            mort_rate = CONFIG["current_mortgage_rate"]
        carry_spread = net_yield - mort_rate

        series.append({
            "ym": ym,
            "price_idx": round(p_val, 1),
            "rent_idx": round(r_val, 1),
            "price_norm97": round(p_val / p_base * 100.0, 1),
            "rent_norm97": round(r_val / r_base * 100.0, 1),
            "pr_ratio": round(pr_ratio, 2),
            "gross_yield": round(gross_yield, 2),
            "net_yield": round(net_yield, 2),
            "mortgage_rate": round(mort_rate, 3),
            "carry_spread": round(carry_spread, 2),
        })

    # 確保整個 1997-至今序列零 NaN 斷層
    for item in series:
        for k, v in item.items():
            if isinstance(v, float) and (np.isnan(v) or np.isinf(v)):
                raise RuntimeError(f"偵測到異常數值 NaN/Inf：{item['ym']} {k}")

    # 計算 1997 至今全周期均值與標準差 (Z-Score)
    pr_arr = np.array([x["pr_ratio"] for x in series])
    sp_arr = np.array([x["carry_spread"] for x in series])
    pr_mean, pr_sd = float(np.mean(pr_arr)), float(np.std(pr_arr))
    sp_mean, sp_sd = float(np.mean(sp_arr)), float(np.std(sp_arr))

    for item in series:
        item["pr_z"] = round((item["pr_ratio"] - pr_mean) / pr_sd, 2)
        item["spread_z"] = round((item["carry_spread"] - sp_mean) / sp_sd, 2)

    # 整理最新一個月港、九、新界三層呎價與真實淨回報（若個別區臨時缺值則自動取最近有效月）
    sorted_p_yms = sorted(prices_dist_map.keys())
    sorted_r_yms = sorted(rents_dist_map.keys())
    latest_dist_ym = sorted_p_yms[-1]
    latest_p_idx = series[-1]["price_idx"]
    scale = latest_p_idx / 319.0

    def latest_valid(dmap, yms, cls, code):
        for ym in reversed(yms):
            val = dmap[ym][cls].get(code)
            if val is not None:
                return val
        return None

    districts = {}
    for code, name in [("HK", "港島區"), ("KLN", "九龍區"), ("NT", "新界區")]:
        p_b = latest_valid(prices_dist_map, sorted_p_yms, "B", code)
        p_c = latest_valid(prices_dist_map, sorted_p_yms, "C", code)
        r_b = latest_valid(rents_dist_map, sorted_r_yms, "B", code)
        r_c = latest_valid(rents_dist_map, sorted_r_yms, "C", code)

        gross_b = round((r_b * 12.0 / p_b) * 100.0, 2) if (p_b and r_b) else None
        gross_c = round((r_c * 12.0 / p_c) * 100.0, 2) if (p_c and r_c) else None
        net_b = round(gross_b * CONFIG["net_rent_factor"], 2) if gross_b else None
        net_c = round(gross_c * CONFIG["net_rent_factor"], 2) if gross_c else None

        districts[code] = {
            "name": name,
            "data_ym": latest_dist_ym,
            "class_b_sqft": p_b,
            "class_c_sqft": p_c,
            "core_railway_sqft": int(round(CONFIG["core_railway_anchors_at_319"][code] * scale / 50) * 50),
            "rent_b_sqft": r_b,
            "rent_c_sqft": r_c,
            "gross_yield_b": gross_b,
            "net_yield_b": net_b,
            "net_yield_c": net_c,
        }

    payload = {
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "latest_ym": series[-1]["ym"],
        "months_count": len(series),
        "config": CONFIG,
        "stats": {
            "pr_mean": round(pr_mean, 2),
            "pr_sd": round(pr_sd, 2),
            "pr_minus_1sd": round(pr_mean - pr_sd, 2),
            "pr_minus_1_5sd": round(pr_mean - 1.5 * pr_sd, 2),
            "spread_mean": round(sp_mean, 2),
            "spread_sd": round(sp_sd, 2),
            "spread_plus_1sd": round(sp_mean + sp_sd, 2),
        },
        "districts": districts,
        "series": series,
    }
    return payload


def save_and_inject(payload, json_path="hk-sniper/market_data.json", html_path="hk-sniper/index.html"):
    Path(json_path).parent.mkdir(parents=True, exist_ok=True)
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f"已輸出最新數據檔: {json_path} (共 {len(payload['series'])} 個月，最新月份: {payload['latest_ym']})")

    if os.path.exists(html_path):
        with open(html_path, "r", encoding="utf-8") as f:
            html = f.read()
        replacement = f"/*__RVD_DATA_START__*/\n    window.RVD_DATA = {json.dumps(payload, ensure_ascii=False)};\n    /*__RVD_DATA_END__*/"
        new_html, count = re.subn(
            r"/\*__RVD_DATA_START__\*/.*?/\*__RVD_DATA_END__\*/",
            lambda _: replacement,
            html,
            flags=re.DOTALL,
        )
        if count > 0:
            with open(html_path, "w", encoding="utf-8") as f:
                f.write(new_html)
            print(f"已自動將完整 {len(payload['series'])} 個月官方數據內嵌至 {html_path}！")
        else:
            raise RuntimeError(f"喺 {html_path} 搵唔到 /*__RVD_DATA_START__*/ 標記區塊！")


if __name__ == "__main__":
    data = build_market_payload()
    save_and_inject(data)
