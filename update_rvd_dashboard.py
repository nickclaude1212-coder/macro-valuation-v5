import json
import os
import re
from datetime import datetime, timedelta, timezone

HKT = timezone(timedelta(hours=8))
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
import requests
import yfinance as yf

# ==========================================
# 1. 香港樓市核心參數（差估署 RVD 去老化雙核版）
# ==========================================
CONFIG = {
    "current_mortgage_rate": 3.375,  # 2026年底主流H按封頂實際年利率 (%)
    "net_rent_factor": 0.78,         # 扣除約22%管理費、差餉地租及維修空置緩衝
    "sqm_to_sqft": 10.7639,          # 標準平方米轉平方呎系數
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
    headers = {"User-Agent": "Mozilla/5.0 (compatible; HKPropertyValuationBot/2.2)"}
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
    best_records = {}
    for sname, df in sheets.items():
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


def build_hk_payload():
    print("正在從差估署 (RVD) 下載 1997 至今 4 份官方 Excel 數據...")
    price_idx_map = extract_monthly_index_series(download_excel_sheets(CONFIG["rvd_urls"]["price_idx"]))
    rent_idx_map = extract_monthly_index_series(download_excel_sheets(CONFIG["rvd_urls"]["rent_idx"]))
    prices_dist_map = extract_district_table(download_excel_sheets(CONFIG["rvd_urls"]["prices_dist"]), is_price=True)
    rents_dist_map = extract_district_table(download_excel_sheets(CONFIG["rvd_urls"]["rents_dist"]), is_price=False)

    common_months = sorted(set(price_idx_map.keys()) & set(rent_idx_map.keys()))
    if len(common_months) < 120:
        raise RuntimeError(f"解析到的有效月份不足 ({len(common_months)} 個月)")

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

    base_ym = common_months[0]
    p_base = price_idx_map[base_ym]["all"]
    r_base = rent_idx_map[base_ym]["all"]

    series = []
    for ym in common_months:
        year = int(ym[:4])
        p_val = price_idx_map[ym]["all"]
        r_val = rent_idx_map[ym]["all"]
        pr_ratio = (p_val / r_val) * 100.0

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

    pr_arr = np.array([x["pr_ratio"] for x in series])
    sp_arr = np.array([x["carry_spread"] for x in series])
    pr_mean, pr_sd = float(np.mean(pr_arr)), float(np.std(pr_arr))
    sp_mean, sp_sd = float(np.mean(sp_arr)), float(np.std(sp_arr))

    for item in series:
        item["pr_z"] = round((item["pr_ratio"] - pr_mean) / pr_sd, 2)
        item["spread_z"] = round((item["carry_spread"] - sp_mean) / sp_sd, 2)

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

    return {
        "updated_at": datetime.now(HKT).strftime("%Y-%m-%d %H:%M HKT"),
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


# ==========================================
# 2. 美國股市真實估值引擎 (1960-至今：CAPE + 10Y美債息差 ERP)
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


def rating_from_z(z: float) -> tuple[str, str]:
    if z >= 2.0:
        return "嚴重高估", "#e11d48"
    if z >= 1.5:
        return "高度高估", "#ea580c"
    if z >= 0.85:
        return "估值偏高", "#d97706"
    if z <= -1.6:
        return "歷史大底", "#0d9488"
    if z <= -0.85:
        return "估值偏低", "#16a34a"
    return "估值合理", "#475569"


def build_us_payload() -> dict:
    print("正在從 FRED (DGS10) 及 Yahoo Finance (^GSPC) 同步最新美股估值數據...")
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
        "history": hist,
    }


def save_and_inject(hk_payload, us_payload, json_path="market_data.json", html_path="index.html"):
    combined = dict(hk_payload)
    combined["us_market"] = us_payload

    Path(json_path).parent.mkdir(parents=True, exist_ok=True)
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(combined, f, ensure_ascii=False, indent=2)
    print(
        f"已輸出最新數據檔: {json_path}｜港樓 {len(hk_payload['series'])} 個月 ({hk_payload['latest_ym']})｜"
        f"美股 {us_payload['summary']['index_pts']}點 ({us_payload['summary']['as_of']})"
    )

    if os.path.exists(html_path):
        with open(html_path, "r", encoding="utf-8") as f:
            html = f.read()
        replacement = (
            f"/*__RVD_DATA_START__*/\n"
            f"    window.RVD_DATA = {json.dumps(hk_payload, ensure_ascii=False)};\n"
            f"    window.US_DATA = {json.dumps(us_payload, ensure_ascii=False)};\n"
            f"    /*__RVD_DATA_END__*/"
        )
        new_html, count = re.subn(
            r"/\*__RVD_DATA_START__\*/.*?/\*__RVD_DATA_END__\*/",
            lambda _: replacement,
            html,
            flags=re.DOTALL,
        )
        if count > 0:
            with open(html_path, "w", encoding="utf-8") as f:
                f.write(new_html)
            print(f"已自動將港樓 ({len(hk_payload['series'])}個月) ＋ 美股最新數據內嵌至 {html_path}！")
        else:
            raise RuntimeError(f"喺 {html_path} 搵唔到 /*__RVD_DATA_START__*/ 標記區塊！")


if __name__ == "__main__":
    hk = build_hk_payload()
    us = build_us_payload()
    save_and_inject(hk, us)
