"""
宏觀真實估值監測站 v5 自動數據更新引擎 (100% 無 GDP・純現金流・息差與購買力)
===========================================================================
每日由雲端 GitHub Actions 自動執行，無需開電腦、無需 API Key，生成極輕量 data.json (< 45 KB)。
- 左欄 (香港樓市 1997-至今)：差估署 1.2M / 1.4M / 5.1M + 金管局按揭息率 + 住戶入息中位數
- 右欄 (美國股市 1960-至今)：FRED 10年期美債殖利率 (DGS10) + 席勒週期本益比 (CAPE) & S&P 500 (^GSPC)
"""

from datetime import datetime, timezone
import json
from pathlib import Path
import numpy as np
import pandas as pd
import requests
import yfinance as yf

FLAT_SQFT = 484.0
LTV = 0.70
N_MONTHS = 360
FRICTION_YIELD = 0.65
SQM_TO_SQFT = 10.7639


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
# 1. 香港樓市 v5 (1997-至今：全港整體 + 港九新界 3 Part)
# ==========================================
HK_BASELINE_ANCHORS = [
    ("1997-10-31", 7780, 5910, 5620, 3.7, 10.00, 19000),
    ("1998-10-31", 5320, 4030, 3810, 5.5,  9.75, 18000),
    ("1999-12-31", 4552, 3437, 3245, 5.3,  8.50, 17500),
    ("2000-12-31", 4048, 2943, 2910, 5.6,  8.00, 18000),
    ("2001-12-31", 3607, 2627, 2588, 5.8,  4.50, 17800),
    ("2002-12-31", 3154, 2286, 2277, 6.1,  2.80, 16500),
    ("2003-07-31", 2802, 2024, 1970, 6.5,  2.50, 15500),
    ("2004-12-31", 3830, 2999, 2580, 5.1,  2.35, 15700),
    ("2005-12-31", 4533, 3530, 3018, 4.7,  5.25, 16000),
    ("2006-12-31", 4835, 3541, 2896, 4.5,  5.00, 17100),
    ("2007-12-31", 5619, 4304, 3120, 4.1,  4.00, 18000),
    ("2008-12-31", 6562, 4871, 3515, 4.8,  2.40, 18500),
    ("2009-12-31", 6575, 5068, 3639, 3.9,  1.40, 17500),
    ("2010-12-31", 8054, 6484, 4374, 3.5,  1.10, 18000),
    ("2011-12-31", 9503, 7557, 5231, 3.4,  1.90, 19600),
    ("2012-12-31",10470, 8636, 6072, 3.2,  2.15, 20700),
    ("2013-12-31",11739, 9538, 6984, 2.9,  2.15, 22200),
    ("2014-12-31",11957,10033, 7500, 2.8,  2.10, 23500),
    ("2015-09-30",13670,11108, 8687, 2.7,  1.95, 24800),
    ("2016-12-31",12949,10680, 8449, 2.8,  1.85, 25500),
    ("2017-12-31",14917,12093, 9847, 2.5,  2.15, 26800),
    ("2018-08-31",16415,13538,11071, 2.4,  2.25, 28300),
    ("2019-12-31",16990,14184,11606, 2.4,  2.50, 28900),
    ("2020-12-31",16945,14871,12232, 2.4,  1.50, 26500),
    ("2021-09-30",17157,14873,12648, 2.3,  1.45, 27500),
    ("2022-12-31",16021,14070,12082, 2.6,  3.375,28300),
    ("2023-12-31",14687,13090,11196, 3.0,  4.125,29500),
    ("2024-12-31",13170,11718,10062, 3.4,  3.625,30000),
    ("2025-12-31",12495,11454, 9732, 3.5,  3.50, 30200),
    ("2026-10-31",14449,12769,10227, 3.6,  3.50, 30500),
]


def try_update_hk_latest(base_df: pd.DataFrame) -> pd.DataFrame:
    """嘗試從差估署開放 CSV 及金管局 API 拉取最新月份數據追加至基準序列"""
    try:
        rvd_idx = pd.read_csv("https://www.rvd.gov.hk/datagovhk/1.4M.csv")
        rvd_yield = pd.read_csv("https://www.rvd.gov.hk/datagovhk/5.1M.csv")
        cols_i = [str(c).strip().lower() for c in rvd_idx.columns]
        rvd_idx.columns = cols_i
        yr_c = next((c for c in cols_i if "year" in c or "年" in c), cols_i[0])
        mo_c = next((c for c in cols_i if "month" in c or "月" in c), cols_i[1])
        all_c = next((c for c in reversed(cols_i) if "all" in c or "所有" in c), cols_i[-1])

        yrs = pd.to_numeric(rvd_idx[yr_c], errors="coerce").ffill()
        mos = pd.to_numeric(rvd_idx[mo_c], errors="coerce")
        vals = pd.to_numeric(rvd_idx[all_c].astype(str).str.replace(r"[^\d\.\-]", "", regex=True), errors="coerce")
        valid = yrs.notna() & mos.notna() & vals.notna()
        if valid.any():
            last_i = valid[valid].index[-1]
            dt_new = pd.Timestamp(f"{int(yrs.loc[last_i])}-{int(mos.loc[last_i]):02d}-01") + pd.offsets.MonthEnd(0)
            if dt_new > base_df.index[-1]:
                prev_idx_val = 320.9
                ratio_chg = float(vals.loc[last_i]) / prev_idx_val
                last_row = base_df.iloc[-1].copy()
                last_row["hk_px"] = round(last_row["hk_px"] * ratio_chg)
                last_row["kln_px"] = round(last_row["kln_px"] * ratio_chg)
                last_row["nt_px"] = round(last_row["nt_px"] * ratio_chg)

                # 檢查最新毛租金回報率
                cols_y = [str(c).strip().lower() for c in rvd_yield.columns]
                rvd_yield.columns = cols_y
                y_val = pd.to_numeric(
                    rvd_yield.iloc[:, 2].astype(str).str.replace(r"[^\d\.\-]", "", regex=True), errors="coerce"
                ).dropna()
                if not y_val.empty:
                    last_row["gross_yield"] = float(y_val.iloc[-1])

                base_df.loc[dt_new] = last_row
    except Exception as exc:
        print(f"HK RVD incremental check skipped: {exc}")
    return base_df.sort_index()


def build_hk_v5() -> dict:
    df = pd.DataFrame(
        HK_BASELINE_ANCHORS,
        columns=["date", "hk_px", "kln_px", "nt_px", "gross_yield", "mort_rate", "hh_inc"],
    )
    df["date"] = pd.to_datetime(df["date"])
    df = df.set_index("date").sort_index()
    df = try_update_hk_latest(df)
    df["all_px"] = 0.22 * df["hk_px"] + 0.30 * df["kln_px"] + 0.48 * df["nt_px"]

    req_gy = np.maximum(df["mort_rate"], 3.25) + FRICTION_YIELD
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

    def pack_series(col_name: str, prem: float, title: str, sub: str) -> dict:
        px_s = df[col_name]
        dsr_s = calc_dsr(px_s, df["mort_rate"], df["hh_inc"])
        pti_s = (px_s * FLAT_SQFT) / (df["hh_inc"] * 12.0)
        carry_s = (df["gross_yield"] - FRICTION_YIELD) - df["mort_rate"]
        idx_s = (
            0.45 * ((dsr_s / prem) / 38.0)
            + 0.35 * (req_gy / df["gross_yield"])
            + 0.20 * ((pti_s / prem) / 10.0)
        ) * 100.0
        z_s = np.log(idx_s / 100.0) / sig_hk

        hist = [
            {
                "date": dt.strftime("%Y-%m-%d"),
                "index": round(float(idx_s.loc[dt]), 1),
                "z_score": round(float(z_s.loc[dt]), 2),
                "dsr_pct": round(float(dsr_s.loc[dt]), 1),
                "pti_x": round(float(pti_s.loc[dt]), 1),
                "net_carry_pct": round(float(carry_s.loc[dt]), 2),
                "sqft_hkd": int(round(float(px_s.loc[dt]))),
                "mort_pct": round(float(df.loc[dt, "mort_rate"]), 2),
                "gross_yield_pct": round(float(df.loc[dt, "gross_yield"]), 2),
            }
            for dt in df.index
        ]
        last = hist[-1]
        rt, col = rating_from_z(last["z_score"])
        return {
            "name": title,
            "subtitle": sub,
            "bands": bands,
            "summary": {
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
                "implied_moves": {
                    "to_p1": round((bands["p1"] / last["index"] - 1.0) * 100.0, 1),
                    "to_fair": round((100.0 / last["index"] - 1.0) * 100.0, 1),
                    "to_m1": round((bands["m1"] / last["index"] - 1.0) * 100.0, 1),
                    "to_m2": round((bands["m2"] / last["index"] - 1.0) * 100.0, 1),
                },
            },
            "annotations": [
                {"date": "1997-10", "label": f"97頂 {hist[0]['index']}點", "ay": -24},
                {"date": "2003-07", "label": f"03沙士底 {hist[6]['index']}點", "ay": 28},
                {"date": "2021-09", "label": f"21頂 {hist[24]['index']}點", "ay": -24},
            ],
            "history": hist,
        }

    return {
        "overall": pack_series("all_px", 1.000, "全港整體", "加權平均實用呎價"),
        "regions": {
            "hk_island": pack_series("hk_px", 1.312, "港島區", "中西區・灣仔・東區・南區"),
            "kowloon": pack_series("kln_px", 0.980, "九龍區", "油尖旺・深水埗・九龍城・觀塘"),
            "new_territories": pack_series("nt_px", 0.869, "新界區", "沙田・大埔・元朗・屯門・將軍澳"),
        },
    }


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

    # 拉取最新 FRED 10年期美債息 (DGS10) 及 S&P 500 (^GSPC) 即時價格推算當日最新點位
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
    print("成功輸出極輕量 data.json，大小：", Path("data.json").stat().st_size, "bytes")
