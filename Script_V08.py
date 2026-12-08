# Standard Python Automation Script for Stock Screening V08
# Anti-Trap Upgrade: 3M YoY>10% + CumYoY>0% + M1>Avg3M + (Foreign+Trust)/5D_Vol > 3% + Avg5D_Vol > 1000 Lots
# Strictly compliant with Code-Data Separation (100% pure ASCII script body)

import os
import sys
import gc
import json
import time
import base64
import shutil
import argparse
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from bs4 import BeautifulSoup
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def get_script_dir():
    return os.path.dirname(os.path.abspath(__file__))


def get_root_dir(script_dir):
    parent = os.path.dirname(script_dir)
    grandparent = os.path.dirname(parent)
    if os.path.basename(script_dir) == "02_Scripts" and os.path.basename(parent) == "System":
        return grandparent
    if os.path.basename(parent) == "02_Versions" and os.path.basename(grandparent) == "System":
        return os.path.dirname(grandparent)
    if os.path.basename(script_dir) == "02_Scripts":
        return parent
    if os.path.basename(parent) == "02_Versions":
        return grandparent
    return script_dir


def find_config_file(root_dir, script_dir, filename):
    candidates = [
        os.path.join(root_dir, "System", "01_Configs", filename),
        os.path.join(script_dir, filename),
        os.path.join(root_dir, "01_Configs", filename),
        os.path.join(root_dir, "System", "02_Versions", "V08_InstitutionalConcentrationAndAntiTrap", filename),
        os.path.join(root_dir, filename),
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    raise FileNotFoundError(f"{filename} not found in expected locations.")


def load_json_config(root_dir, script_dir):
    path = find_config_file(root_dir, script_dir, "data_V08.json")
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def load_html_template(root_dir, script_dir):
    path = find_config_file(root_dir, script_dir, "dashboard_template.html")
    with open(path, "r", encoding="utf-8") as f:
        return f.read()


def load_private_portfolio(root_dir):
    p_path = os.path.join(root_dir, "System", "01_Configs", "portfolio.json")
    if os.path.exists(p_path):
        try:
            with open(p_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, list) else []
        except Exception:
            return []
    return []


def encrypt_payload_aes_gcm(data_obj, password, iterations=200000):
    plaintext = json.dumps(data_obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    salt = os.urandom(16)
    iv = os.urandom(12)
    kdf = PBKDF2HMAC(
        algorithm=hashes.SHA256(),
        length=32,
        salt=salt,
        iterations=iterations,
    )
    key = kdf.derive(password.encode("utf-8"))
    ct_with_tag = AESGCM(key).encrypt(iv, plaintext, None)
    return {
        "encrypted": True,
        "iter": iterations,
        "salt": base64.b64encode(salt).decode("ascii"),
        "iv": base64.b64encode(iv).decode("ascii"),
        "ct": base64.b64encode(ct_with_tag).decode("ascii"),
    }


def prev_year_month(year, month, steps_back):
    y, m = year, month
    for _ in range(steps_back):
        m -= 1
        if m == 0:
            m = 12
            y -= 1
    return y, m


def parse_safe_float(val_str, allow_negative=False):
    if val_str is None:
        return None
    s = str(val_str).strip().replace(",", "")
    if s in ("", "-", "N/A", "nan", "None"):
        return None
    try:
        v = float(s)
        if not allow_negative and v <= 0:
            return None
        return v
    except ValueError:
        return None


def fetch_official_valuations():
    val_map = {}
    val_dates = []

    def roc_to_ad_date(roc_str):
        s = str(roc_str or "").strip()
        if len(s) == 7 and s.isdigit():
            y = int(s[:3]) + 1911
            return f"{y}-{s[3:5]}-{s[5:7]}"
        return None

    try:
        r_tw = requests.get("https://openapi.twse.com.tw/v1/exchangeReport/BWIBBU_ALL", timeout=12)
        r_tw.encoding = "utf-8"
        for item in r_tw.json():
            cid = str(item.get("Code", "")).strip()
            if cid:
                pe = parse_safe_float(item.get("PEratio"))
                dy = parse_safe_float(item.get("DividendYield")) or 0.0
                dt = roc_to_ad_date(item.get("Date"))
                if dt:
                    val_dates.append(dt)
                val_map[cid] = {"pe": pe, "dividend_yield": dy, "val_date": dt}
    except Exception:
        pass

    try:
        r_tp = requests.get("https://www.tpex.org.tw/openapi/v1/tpex_mainboard_peratio_analysis", timeout=12)
        r_tp.encoding = "utf-8"
        for item in r_tp.json():
            cid = str(item.get("SecuritiesCompanyCode", "")).strip()
            if cid:
                pe = parse_safe_float(item.get("PriceEarningRatio"))
                dy = parse_safe_float(item.get("YieldRatio")) or 0.0
                dt = roc_to_ad_date(item.get("Date"))
                if dt:
                    val_dates.append(dt)
                val_map[cid] = {"pe": pe, "dividend_yield": dy, "val_date": dt}
    except Exception:
        pass

    mode_dt = max(set(val_dates), key=val_dates.count) if val_dates else "N/A"
    return val_map, mode_dt


def fetch_mops_html_month(roc_year, month):
    out = {}
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    for mkt in ["sii", "otc"]:
        for ky in ["0", "1"]:
            url = f"https://mopsov.twse.com.tw/nas/t21/{mkt}/t21sc03_{roc_year}_{month}_{ky}.html"
            for attempt in range(3):
                try:
                    resp = requests.get(url, headers=headers, timeout=12)
                    if resp.status_code == 404:
                        break
                    if resp.status_code == 200 and len(resp.content) > 800:
                        resp.encoding = "big5"
                        soup = BeautifulSoup(resp.text, "html.parser")
                        for tr in soup.find_all("tr"):
                            tds = [td.get_text(strip=True).replace(",", "") for td in tr.find_all("td")]
                            if len(tds) >= 10 and tds[0].isdigit() and len(tds[0]) == 4:
                                rev_v = parse_safe_float(tds[2], allow_negative=False)
                                yoy_v = parse_safe_float(tds[6], allow_negative=True)
                                cum_v = parse_safe_float(tds[9], allow_negative=True)
                                if rev_v is not None and yoy_v is not None:
                                    out[tds[0]] = {
                                        "rev": rev_v,
                                        "yoy": yoy_v,
                                        "cum_yoy": cum_v if cum_v is not None else yoy_v,
                                    }
                        break
                except Exception:
                    pass
                time.sleep(0.7 * (attempt + 1))
            time.sleep(0.4)
    return out


def fetch_official_3m_revenues(codes, dl, rev_start_str, params):
    min_yoy = float(params.get("min_monthly_yoy_pct", 10.0))
    min_cum = float(params.get("min_cum_yoy_pct", 0.0))

    latest_openapi_map = {}
    ym_counter = {}

    key_code = "\u516c\u53f8\u4ee3\u865f"
    key_ym = "\u8cc7\u6599\u5e74\u6708"
    key_rev = "\u71df\u696d\u6536\u5165-\u7576\u6708\u71df\u6536"
    key_yoy = "\u71df\u696d\u6536\u5165-\u53bb\u5e74\u540c\u6708\u589e\u6e1b(%)"
    key_cum = "\u7d2f\u8a08\u71df\u696d\u6536\u5165-\u524d\u671f\u6bd4\u8f03\u589e\u6e1b(%)"

    for api_url in [
        "https://openapi.twse.com.tw/v1/opendata/t187ap05_L",
        "https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap05_O",
    ]:
        try:
            r = requests.get(api_url, timeout=12)
            r.encoding = "utf-8"
            for item in r.json():
                cid = str(item.get(key_code, "")).strip()
                ym_s = str(item.get(key_ym, "")).strip()
                rev_v = parse_safe_float(item.get(key_rev), allow_negative=False)
                yoy_v = parse_safe_float(item.get(key_yoy), allow_negative=True)
                cum_v = parse_safe_float(item.get(key_cum), allow_negative=True)
                if cid and len(ym_s) == 5 and rev_v is not None and yoy_v is not None:
                    ad_y = int(ym_s[:3]) + 1911
                    ad_m = int(ym_s[3:])
                    latest_openapi_map[(cid, ad_y, ad_m)] = {
                        "rev": rev_v,
                        "yoy": yoy_v,
                        "cum_yoy": cum_v if cum_v is not None else yoy_v,
                    }
                    ym_counter[(ad_y, ad_m)] = ym_counter.get((ad_y, ad_m), 0) + 1
        except Exception:
            pass

    now = datetime.now()
    prev_cal_ym = prev_year_month(now.year, now.month, 1)

    if ym_counter:
        base_y, base_m = max(ym_counter.items(), key=lambda x: x[1])[0]
    else:
        step = 1 if now.day >= 11 else 2
        base_y, base_m = prev_year_month(now.year, now.month, step)

    y2, m2 = prev_year_month(base_y, base_m, 1)
    y3, m3 = prev_year_month(base_y, base_m, 2)
    candidate_months = [(y3, m3), (y2, m2), (base_y, base_m)]

    if prev_cal_ym > (base_y, base_m):
        candidate_months.append(prev_cal_ym)

    mops_by_ym = {}
    for (yy, mm) in candidate_months:
        roc_y = yy - 1911
        month_dict = fetch_mops_html_month(roc_y, mm)
        for cid in codes:
            if (cid, yy, mm) in latest_openapi_map:
                month_dict[cid] = latest_openapi_map[(cid, yy, mm)]
        mops_by_ym[(yy, mm)] = month_dict

    def pack_rev_dict(end_y, end_m, d3, d2, d1, src_tag):
        m3_y, m2_y, m1_y = d3["yoy"], d2["yoy"], d1["yoy"]
        r3_v, r2_v, r1_v = d3["rev"], d2["rev"], d1["rev"]
        cum_y = d1["cum_yoy"]
        avg_rev3 = (r3_v + r2_v + r1_v) / 3.0
        m1_gt_avg3 = r1_v > avg_rev3
        yoy_gt10 = (m3_y > min_yoy) and (m2_y > min_yoy) and (m1_y > min_yoy)
        cum_gt0 = cum_y > min_cum
        return {
            "latest_rev_ym": f"{end_y}/{end_m:02d}",
            "m3_yoy": m3_y,
            "m2_yoy": m2_y,
            "m1_yoy": m1_y,
            "avg3_yoy": (m3_y + m2_y + m1_y) / 3.0,
            "cum_yoy": cum_y,
            "m1_gt_avg3": m1_gt_avg3,
            "consecutive_pos": (m3_y > 0) and (m2_y > 0) and (m1_y > 0),
            "fund_pass": bool(yoy_gt10 and cum_gt0 and m1_gt_avg3),
            "source": src_tag,
            "success": True,
        }

    rev_results = {}
    for cid in codes:
        if len(candidate_months) == 4 and (cid in mops_by_ym[candidate_months[3]]):
            seq = candidate_months[1:4]
        else:
            seq = candidate_months[0:3]

        objs = [mops_by_ym[ym].get(cid) for ym in seq]
        end_y, end_m = seq[-1]
        if all(o is not None for o in objs):
            rev_results[cid] = pack_rev_dict(end_y, end_m, objs[0], objs[1], objs[2], "MOPS_OFFICIAL")
            continue

        try:
            df_rev = dl.taiwan_stock_month_revenue(stock_id=cid, start_date=rev_start_str)
            if df_rev is not None and not df_rev.empty:
                df_rev = df_rev.sort_values(["revenue_year", "revenue_month"]).reset_index(drop=True)
                rmap = {(int(r["revenue_year"]), int(r["revenue_month"])): float(r["revenue"]) for _, r in df_rev.iterrows()}
                fb_objs = []
                for idx_m, (yy, mm) in enumerate(seq):
                    if objs[idx_m] is not None:
                        fb_objs.append(objs[idx_m])
                    else:
                        curr_r = rmap.get((yy, mm))
                        prev_r = rmap.get((yy - 1, mm))
                        if curr_r is not None and prev_r and prev_r > 0:
                            # Compute YTD cumulative YoY
                            ytd_curr = sum(rmap.get((yy, m_i), 0.0) for m_i in range(1, mm + 1))
                            ytd_prev = sum(rmap.get((yy - 1, m_i), 0.0) for m_i in range(1, mm + 1))
                            c_yoy = ((ytd_curr - ytd_prev) / ytd_prev * 100.0) if ytd_prev > 0 else (((curr_r - prev_r) / prev_r) * 100.0)
                            fb_objs.append({
                                "rev": curr_r / 1000.0,
                                "yoy": ((curr_r - prev_r) / prev_r) * 100.0,
                                "cum_yoy": c_yoy,
                            })
                if len(fb_objs) == 3:
                    rev_results[cid] = pack_rev_dict(end_y, end_m, fb_objs[0], fb_objs[1], fb_objs[2], "FINMIND_FALLBACK")
                    continue
        except Exception:
            pass

        rev_results[cid] = {
            "latest_rev_ym": None,
            "m3_yoy": 0.0,
            "m2_yoy": 0.0,
            "m1_yoy": 0.0,
            "avg3_yoy": 0.0,
            "cum_yoy": 0.0,
            "m1_gt_avg3": False,
            "consecutive_pos": False,
            "fund_pass": False,
            "source": "ERROR",
            "success": False,
        }

    return rev_results


def extract_field_series(df_batch, ticker_symbol, field_name):
    if df_batch is None or df_batch.empty:
        return None
    try:
        if isinstance(df_batch.columns, pd.MultiIndex):
            if field_name in df_batch.columns.get_level_values(0):
                sub = df_batch[field_name]
                if isinstance(sub, pd.DataFrame) and ticker_symbol in sub.columns:
                    s = sub[ticker_symbol].dropna()
                    return s if not s.empty else None
            if ticker_symbol in df_batch.columns.get_level_values(0):
                sub = df_batch[ticker_symbol]
                if field_name in sub.columns:
                    s = sub[field_name].dropna()
                    return s if not s.empty else None
        elif field_name in df_batch.columns:
            s = df_batch[field_name].dropna()
            return s if not s.empty else None
    except Exception:
        return None
    return None


def compute_volume_ratio(vol_series, short_d=5, long_d=20):
    if vol_series is None or len(vol_series) < long_d:
        return 1.0
    now_dt = datetime.now()
    today_str = now_dt.strftime("%Y-%m-%d")
    last_dt = pd.to_datetime(vol_series.index[-1]).strftime("%Y-%m-%d")

    v_live = vol_series.astype(float)
    live_long = float(v_live.tail(long_d).mean())
    live_ratio = (float(v_live.tail(short_d).mean()) / live_long) if live_long > 0 else 1.0

    if last_dt == today_str and now_dt.hour < 14 and len(v_live) >= (long_d + 1):
        v_closed = v_live.iloc[:-1]
        closed_long = float(v_closed.tail(long_d).mean())
        closed_ratio = (float(v_closed.tail(short_d).mean()) / closed_long) if closed_long > 0 else 1.0
        return max(live_ratio, closed_ratio)

    return live_ratio


def batch_fetch_prices_and_volumes(codes, params, dl, price_start_str):
    ma_period = int(params.get("ma_period", 60))
    vol_s = int(params.get("vol_short_days", 5))
    vol_l = int(params.get("vol_long_days", 20))
    price_period = params.get("price_period", "6mo")
    price_map = {}

    def build_price_entry(s_close, s_vol, last_dt_str):
        ma60_val = float(s_close.rolling(window=ma_period).mean().iloc[-1])
        ma10_val = float(s_close.rolling(window=min(10, len(s_close))).mean().iloc[-1])
        close_val = float(s_close.iloc[-1])
        bias_val = ((close_val - ma60_val) / ma60_val) * 100.0
        reclaim_val = max(0.0, ((ma60_val - close_val) / close_val) * 100.0) if close_val > 0 else 0.0
        v_ratio = compute_volume_ratio(s_vol, vol_s, vol_l)

        vol_by_date = {}
        tail5_lots = 0.0
        if s_vol is not None and not s_vol.empty:
            for idx_dt, v_sh in s_vol.tail(25).items():
                dt_k = pd.to_datetime(idx_dt).strftime("%Y-%m-%d")
                vol_by_date[dt_k] = float(v_sh) / 1000.0
            tail5_lots = float(s_vol.tail(5).sum()) / 1000.0

        return {
            "close": close_val,
            "ma60": ma60_val,
            "ma10": ma10_val,
            "bias_pct": bias_val,
            "reclaim_pct": reclaim_val,
            "vol_ratio": v_ratio,
            "vol_by_date": vol_by_date,
            "tail5_vol_lots": tail5_lots,
            "above_ma60": close_val > ma60_val,
            "price_date": last_dt_str,
            "success": True,
        }

    try:
        import yfinance as yf
        tw_tickers = [f"{c}.TW" for c in codes]
        df_tw = yf.download(tw_tickers, period=price_period, auto_adjust=False, progress=False, threads=True)
        missing_codes = []

        for c in codes:
            sym = f"{c}.TW"
            s_close = extract_field_series(df_tw, sym, "Close")
            s_vol = extract_field_series(df_tw, sym, "Volume")
            if s_close is not None and len(s_close) >= ma_period:
                last_dt = pd.to_datetime(s_close.index[-1]).strftime("%Y-%m-%d")
                price_map[c] = build_price_entry(s_close, s_vol, last_dt)
            else:
                missing_codes.append(c)

        if missing_codes:
            two_tickers = [f"{c}.TWO" for c in missing_codes]
            df_two = yf.download(two_tickers, period=price_period, auto_adjust=False, progress=False, threads=True)
            for c in missing_codes:
                sym = f"{c}.TWO"
                s_close = extract_field_series(df_two, sym, "Close")
                s_vol = extract_field_series(df_two, sym, "Volume")
                if s_close is not None and len(s_close) >= ma_period:
                    last_dt = pd.to_datetime(s_close.index[-1]).strftime("%Y-%m-%d")
                    price_map[c] = build_price_entry(s_close, s_vol, last_dt)
    except Exception:
        pass

    for c in codes:
        if c not in price_map:
            try:
                df_fm = dl.taiwan_stock_daily(stock_id=c, start_date=price_start_str)
                if df_fm is not None and not df_fm.empty and len(df_fm) >= ma_period:
                    df_fm = df_fm.sort_values("date").reset_index(drop=True)
                    s_close = df_fm["close"].astype(float)
                    s_vol = df_fm["Trading_Volume"].astype(float)
                    s_vol.index = pd.to_datetime(df_fm["date"])
                    last_dt = str(df_fm["date"].iloc[-1])
                    price_map[c] = build_price_entry(s_close, s_vol, last_dt)
                    continue
            except Exception:
                pass
            price_map[c] = {
                "close": None,
                "ma60": None,
                "ma10": None,
                "bias_pct": None,
                "reclaim_pct": None,
                "vol_ratio": 1.0,
                "vol_by_date": {},
                "tail5_vol_lots": 0.0,
                "above_ma60": False,
                "price_date": None,
                "success": False,
            }

    return price_map


def fetch_stock_institutional_flows(dl, stock_code, inst_start_str, foreign_days):
    for attempt in range(3):
        try:
            df_inst = dl.taiwan_stock_institutional_investors(stock_id=stock_code, start_date=inst_start_str)
            if df_inst is not None and not df_inst.empty:
                df_inst["buy"] = df_inst["buy"].astype(float)
                df_inst["sell"] = df_inst["sell"].astype(float)
                df_inst["net"] = df_inst["buy"] - df_inst["sell"]

                all_dates = sorted(df_inst["date"].unique().tolist())
                last_dates = all_dates[-foreign_days:]
                if last_dates:
                    sub = df_inst[df_inst["date"].isin(last_dates)]
                    for_net = float(sub[sub["name"].isin(["Foreign_Investor", "Foreign_Dealer_Self"])]["net"].sum()) / 1000.0
                    tru_net = float(sub[sub["name"] == "Investment_Trust"]["net"].sum()) / 1000.0
                    return stock_code, {
                        "foreign_5d_lots": for_net,
                        "trust_5d_lots": tru_net,
                        "inst_5d_lots": for_net + tru_net,
                        "last_dates": [str(d) for d in last_dates],
                        "inst_date": str(last_dates[-1]),
                        "success": True,
                    }
        except Exception:
            time.sleep(0.4 * (attempt + 1))

    return stock_code, {
        "foreign_5d_lots": 0.0,
        "trust_5d_lots": 0.0,
        "inst_5d_lots": 0.0,
        "last_dates": [],
        "inst_date": None,
        "success": False,
    }


def classify_and_diagnose(p_res, r_res, f_res, inst_vol_pct, avg5_vol_lots, avg5_turnover_yi, config):
    quads = config["quadrants"]
    dtpl = config["diagnosis_templates"]
    clbls = config["chip_labels"]
    params = config["parameters"]

    sweet_max = float(params.get("sweet_spot_max_bias_pct", 12.5))
    min_inst_pct = float(params.get("min_inst_vol_pct", 3.0))
    min_vol_lots = float(params.get("min_avg5_vol_lots", 1000.0))
    min_turn_yi = float(params.get("min_avg5_turnover_yi", 3.0))

    above_ma = bool(p_res["above_ma60"])
    fund_pass = bool(r_res["fund_pass"])
    consec_pos = bool(r_res["consecutive_pos"])

    for_lots = f_res["foreign_5d_lots"]
    tru_lots = f_res["trust_5d_lots"]
    inst_lots = f_res["inst_5d_lots"]

    chip_pass = (inst_lots > 0) and (inst_vol_pct > min_inst_pct)
    liq_pass = (avg5_vol_lots > min_vol_lots) or (avg5_turnover_yi > min_turn_yi)
    strict_all_pass = bool(fund_pass and chip_pass and liq_pass)

    if for_lots > 0 and tru_lots > 0:
        chip_tag = clbls["BOTH_BUY"]
    elif inst_lots > 0 and for_lots >= tru_lots:
        chip_tag = clbls["FOREIGN_LEAD"]
    elif inst_lots > 0 and tru_lots > for_lots:
        chip_tag = clbls["TRUST_LEAD"]
    else:
        chip_tag = clbls["WEAK_OR_SELL"]

    bias = p_res["bias_pct"] if p_res["bias_pct"] is not None else 0.0
    reclaim = p_res["reclaim_pct"] if p_res["reclaim_pct"] is not None else 0.0
    ma60_val = p_res["ma60"] if p_res["ma60"] is not None else 0.0

    fmt = {
        "avg_yoy": r_res["avg3_yoy"],
        "inst_vol_pct": inst_vol_pct,
        "bias": bias,
        "reclaim_pct": reclaim,
        "ma60": ma60_val,
        "chip_tag": chip_tag,
    }

    if strict_all_pass and above_ma:
        if bias <= sweet_max:
            q_key = "Q1A_SWEET"
            diag = dtpl["Q1A_SWEET"].format(**fmt)
        else:
            q_key = "Q1B_EXTENDED"
            diag = dtpl["Q1B_EXTENDED"].format(**fmt)
    elif strict_all_pass and (not above_ma):
        q_key = "Q2_VALUE_DIP"
        diag = dtpl["Q2_VALUE_DIP"].format(**fmt)
    elif above_ma and consec_pos:
        q_key = "Q3_TREND_HOLD"
        diag = dtpl["Q3_TREND_HOLD"].format(**fmt)
    elif above_ma and (not consec_pos):
        q_key = "Q4_TECH_ONLY"
        diag = dtpl["Q4_TECH_ONLY"].format(**fmt)
    else:
        q_key = "Q5_AVOID"
        if fund_pass:
            diag = dtpl["Q5_AVOID_CHIP"].format(**fmt)
        else:
            diag = dtpl["Q5_AVOID_FUND"].format(**fmt)

    return q_key, quads[q_key]["label"], chip_tag, chip_pass, liq_pass, diag


def get_market_regime_text(df_results, config):
    rules = config["market_regime_rules"]
    total = len(df_results)
    ma_cnt = int(df_results["above_ma60"].sum())
    ma_rate = (ma_cnt / total * 100.0) if total > 0 else 0.0
    if ma_rate >= float(rules["bull_threshold_pct"]):
        return rules["bull_label"].format(ma_rate=ma_rate), "E2EFDA", "274E13"
    if ma_rate >= float(rules["neutral_threshold_pct"]):
        return rules["neutral_label"].format(ma_rate=ma_rate), "FFF2CC", "7F6000"
    return rules["bear_label"].format(ma_rate=ma_rate), "FCE4D6", "9C0006"


def build_html_dashboard(output_path, html_template, df_results, meta_dates, seed_portfolio=None, encrypt_pwd=None):
    total_n = len(df_results)
    above_cnt = int(df_results["above_ma60"].sum())
    above_rate = (above_cnt / total_n * 100.0) if total_n > 0 else 0.0

    clean_records = []
    for _, r in df_results.iterrows():
        clean_records.append({
            "code": str(r["code"]),
            "name": str(r["name"]),
            "sector": str(r["sector"]),
            "quad_key": str(r["quad_key"]),
            "quad_label": str(r["quad_label"]),
            "chip_tag": str(r["chip_tag"]),
            "both_buy": bool(r["both_buy"]),
            "fund_pass": bool(r["fund_pass"]),
            "diagnosis": str(r["diagnosis"]),
            "close": round(float(r["close"] or 0), 2),
            "ma60": round(float(r["ma60"] or 0), 2),
            "ma10": round(float(r["ma10"] or 0), 2),
            "bias_pct": round(float(r["bias_pct"] or 0), 2),
            "reclaim_pct": round(float(r["reclaim_pct"] or 0), 2),
            "vol_ratio": round(float(r["vol_ratio"] or 1.0), 2),
            "avg5_vol_lots": round(float(r["avg5_vol_lots"] or 0), 1),
            "inst_vol_pct": round(float(r["inst_vol_pct"] or 0), 2),
            "above_ma60": bool(r["above_ma60"]),
            "latest_rev_ym": str(r["latest_rev_ym"] or "-"),
            "m3_yoy": round(float(r["m3_yoy"] or 0), 2),
            "m2_yoy": round(float(r["m2_yoy"] or 0), 2),
            "m1_yoy": round(float(r["m1_yoy"] or 0), 2),
            "avg3_yoy": round(float(r["avg3_yoy"] or 0), 2),
            "cum_yoy": round(float(r["cum_yoy"] or 0), 2),
            "m1_gt_avg3": bool(r["m1_gt_avg3"]),
            "consecutive_pos": bool(r["consecutive_pos"]),
            "foreign_5d_lots": round(float(r["foreign_5d_lots"] or 0), 1),
            "trust_5d_lots": round(float(r["trust_5d_lots"] or 0), 1),
            "pe_ratio": round(float(r["pe_ratio"]), 1) if pd.notna(r["pe_ratio"]) and r["pe_ratio"] is not None else None,
            "dividend_yield": round(float(r["dividend_yield"] or 0), 2),
        })

    app_data = {
        "meta": {
            "price_date": meta_dates["price_date"],
            "rev_ym": meta_dates["rev_ym"],
            "inst_date": meta_dates["inst_date"],
            "val_date": meta_dates["val_date"],
            "above_ma_count": above_cnt,
            "above_ma_rate": round(above_rate, 2),
        },
        "seed_portfolio": seed_portfolio if seed_portfolio is not None else [],
        "stocks": clean_records,
    }

    if encrypt_pwd:
        envelope = encrypt_payload_aes_gcm(app_data, encrypt_pwd)
    else:
        envelope = {"encrypted": False, "data": app_data}

    payload_json = json.dumps(envelope, ensure_ascii=False, separators=(",", ":"))
    rendered = html_template.replace("__DASHBOARD_PAYLOAD_JSON__", payload_json)

    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(rendered)


def build_excel_report(output_path, config, df_results, meta_dates):
    cols = config["columns"]
    ecfg = config["excel_config"]
    colors = ecfg["colors"]
    quads = config["quadrants"]
    yes_lbl = ecfg["yes_label"]
    no_lbl = ecfg["no_label"]
    pe_loss_lbl = ecfg["pe_loss_label"]
    top_n = int(config["parameters"].get("watchlist_top_n", 20))
    both_buy_lbl = config["chip_labels"]["BOTH_BUY"]

    thin_border = Border(
        left=Side(style="thin", color="D0D7DE"),
        right=Side(style="thin", color="D0D7DE"),
        top=Side(style="thin", color="D0D7DE"),
        bottom=Side(style="thin", color="D0D7DE"),
    )

    wb = None
    try:
        wb = openpyxl.Workbook()
        ws_dash = wb.active
        ws_dash.title = ecfg["sheet_dashboard"]
        ws_dash.views.sheetView[0].showGridLines = True

        ws_dash.merge_cells("A1:F1")
        ws_dash["A1"].value = ecfg["dashboard_title"]
        ws_dash["A1"].font = Font(name="Microsoft JhengHei", size=15, bold=True, color="FFFFFF")
        ws_dash["A1"].fill = PatternFill(start_color=colors["navy_header"], end_color=colors["navy_header"], fill_type="solid")
        ws_dash["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.row_dimensions[1].height = 38

        ws_dash.merge_cells("A2:F2")
        ws_dash["A2"].value = (
            f"Data Cutoff -> Price/Vol: {meta_dates['price_date']} | Official MOPS Revenue: {meta_dates['rev_ym']} "
            f"| Foreign+Trust 5D: {meta_dates['inst_date']} | Official PE: {meta_dates['val_date']}"
        )
        ws_dash["A2"].font = Font(name="Microsoft JhengHei", size=10, italic=True, color="1F497D")
        ws_dash["A2"].fill = PatternFill(start_color=colors["kpi_bg"], end_color=colors["kpi_bg"], fill_type="solid")
        ws_dash["A2"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.row_dimensions[2].height = 24

        ws_dash.merge_cells("A4:F4")
        ws_dash["A4"].value = ecfg["sec_thermometer"]
        ws_dash["A4"].font = Font(name="Microsoft JhengHei", size=12, bold=True, color="FFFFFF")
        ws_dash["A4"].fill = PatternFill(start_color=colors["sub_header"], end_color=colors["sub_header"], fill_type="solid")
        ws_dash["A4"].alignment = Alignment(horizontal="left", vertical="center")
        ws_dash.row_dimensions[4].height = 28

        regime_text, reg_bg, reg_fg = get_market_regime_text(df_results, config)
        ws_dash.merge_cells("A5:F5")
        ws_dash["A5"].value = regime_text
        ws_dash["A5"].font = Font(name="Microsoft JhengHei", size=11, bold=True, color=reg_fg)
        ws_dash["A5"].fill = PatternFill(start_color=reg_bg, end_color=reg_bg, fill_type="solid")
        ws_dash["A5"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_dash.row_dimensions[5].height = 42
        for c_i in range(1, 7):
            ws_dash.cell(row=5, column=c_i).border = thin_border

        ws_dash.merge_cells("A7:F7")
        ws_dash["A7"].value = ecfg["sec_why_value"]
        ws_dash["A7"].font = Font(name="Microsoft JhengHei", size=12, bold=True, color="FFFFFF")
        ws_dash["A7"].fill = PatternFill(start_color=colors["sub_header"], end_color=colors["sub_header"], fill_type="solid")
        ws_dash["A7"].alignment = Alignment(horizontal="left", vertical="center")
        ws_dash.row_dimensions[7].height = 28

        ws_dash.merge_cells("B8:D8")
        ws_dash.merge_cells("E8:F8")
        ws_dash["A8"].value = ecfg["why_headers"][0]
        ws_dash["B8"].value = ecfg["why_headers"][1]
        ws_dash["E8"].value = ecfg["why_headers"][2]
        for c_i in range(1, 7):
            c_cell = ws_dash.cell(row=8, column=c_i)
            c_cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="FFFFFF")
            c_cell.fill = PatternFill(start_color=colors["teal_header"], end_color=colors["teal_header"], fill_type="solid")
            c_cell.alignment = Alignment(horizontal="center", vertical="center")
            c_cell.border = thin_border
        ws_dash.row_dimensions[8].height = 26

        for idx_w, w_row in enumerate(ecfg["why_rows"]):
            r_w = 9 + idx_w
            ws_dash.merge_cells(start_row=r_w, start_column=2, end_row=r_w, end_column=4)
            ws_dash.merge_cells(start_row=r_w, start_column=5, end_row=r_w, end_column=6)
            ws_dash.cell(row=r_w, column=1, value=w_row[0]).font = Font(name="Microsoft JhengHei", size=10, bold=True)
            ws_dash.cell(row=r_w, column=2, value=w_row[1]).font = Font(name="Microsoft JhengHei", size=10)
            ws_dash.cell(row=r_w, column=5, value=w_row[2]).font = Font(name="Microsoft JhengHei", size=10, bold=True, color="1F4E78")
            ws_dash.row_dimensions[r_w].height = 30
            for c_i in range(1, 7):
                c_cell = ws_dash.cell(row=r_w, column=c_i)
                c_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                bg_w = "FFF2CC" if idx_w == 4 else ("FFFFFF" if idx_w % 2 == 0 else colors["zebra_bg"])
                c_cell.fill = PatternFill(start_color=bg_w, end_color=bg_w, fill_type="solid")
                c_cell.border = thin_border

        sec3_r = 15
        ws_dash.merge_cells(f"A{sec3_r}:F{sec3_r}")
        ws_dash[f"A{sec3_r}"].value = ecfg["sec_quadrant_summary"]
        ws_dash[f"A{sec3_r}"].font = Font(name="Microsoft JhengHei", size=12, bold=True, color="FFFFFF")
        ws_dash[f"A{sec3_r}"].fill = PatternFill(start_color=colors["sub_header"], end_color=colors["sub_header"], fill_type="solid")
        ws_dash[f"A{sec3_r}"].alignment = Alignment(horizontal="left", vertical="center")
        ws_dash.row_dimensions[sec3_r].height = 28

        hdr_r = sec3_r + 1
        for c_i, h_txt in enumerate(ecfg["quad_headers"], 1):
            cell = ws_dash.cell(row=hdr_r, column=c_i, value=h_txt)
            cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=colors["teal_header"], end_color=colors["teal_header"], fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
        ws_dash.row_dimensions[hdr_r].height = 26

        q_order = ["Q1A_SWEET", "Q1B_EXTENDED", "Q2_VALUE_DIP", "Q3_TREND_HOLD", "Q4_TECH_ONLY", "Q5_AVOID"]
        total_n = len(df_results)
        for idx_q, q_k in enumerate(q_order):
            r_q = hdr_r + 1 + idx_q
            q_info = quads[q_k]
            cnt = int((df_results["quad_key"] == q_k).sum())
            share = (cnt / total_n) if total_n > 0 else 0.0

            ws_dash.cell(row=r_q, column=1, value=q_info["label"]).alignment = Alignment(horizontal="left", vertical="center")
            ws_dash.cell(row=r_q, column=2, value=cnt).alignment = Alignment(horizontal="center", vertical="center")
            c_sh = ws_dash.cell(row=r_q, column=3, value=share)
            c_sh.number_format = "0.0%"
            c_sh.alignment = Alignment(horizontal="center", vertical="center")
            ws_dash.cell(row=r_q, column=4, value=q_info["condition_desc"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws_dash.cell(row=r_q, column=5, value=q_info["meaning"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws_dash.cell(row=r_q, column=6, value=q_info["action"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            ws_dash.row_dimensions[r_q].height = 36
            q_fill = PatternFill(start_color=q_info["bg_color"], end_color=q_info["bg_color"], fill_type="solid")
            for c_i in range(1, 7):
                cell = ws_dash.cell(row=r_q, column=c_i)
                cell.font = Font(
                    name="Microsoft JhengHei",
                    size=10,
                    bold=(c_i in (1, 2, 6)),
                    color=q_info["text_color"] if c_i in (1, 2, 6) else "000000",
                )
                cell.fill = q_fill
                cell.border = thin_border

        dash_widths = [26, 10, 10, 38, 48, 46]
        for idx_col, w_val in enumerate(dash_widths, 1):
            ws_dash.column_dimensions[get_column_letter(idx_col)].width = w_val

        # 20 Columns (A..T) putting user-requested Institutional Concentration % front and center
        stock_headers = [
            cols["stock_code"],
            cols["stock_name"],
            cols["sector"],
            cols["quadrant"],
            cols["chip_consensus"],
            cols["inst_vol_pct"],
            cols["foreign_5d_lots"],
            cols["trust_5d_lots"],
            cols["avg5_vol_lots"],
            cols["close_price"],
            cols["ma60_price"],
            cols["bias_pct"],
            cols["reclaim_pct"],
            cols["latest_rev_ym"],
            cols["avg3_yoy"],
            cols["m1_yoy"],
            cols["cum_yoy"],
            cols["m1_vs_avg3"],
            cols["pe_ratio"],
            cols["plain_diagnosis"],
        ]

        def render_stock_table(ws, header_row, df_sub):
            for col_i, h_text in enumerate(stock_headers, 1):
                cell = ws.cell(row=header_row, column=col_i, value=h_text)
                cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color=colors["teal_header"], end_color=colors["teal_header"], fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = thin_border
            ws.row_dimensions[header_row].height = 28

            start_r = header_row + 1
            for idx_r, row in df_sub.iterrows():
                r = start_r + idx_r
                q_info = quads[row["quad_key"]]

                ws.cell(row=r, column=1, value=str(row["code"])).alignment = Alignment(horizontal="center", vertical="center")
                ws.cell(row=r, column=2, value=str(row["name"])).alignment = Alignment(horizontal="center", vertical="center")
                ws.cell(row=r, column=3, value=str(row["sector"])).alignment = Alignment(horizontal="center", vertical="center")
                ws.cell(row=r, column=4, value=str(row["quad_label"])).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(row=r, column=5, value=str(row["chip_tag"])).alignment = Alignment(horizontal="center", vertical="center")

                c_ivp = ws.cell(row=r, column=6, value=(float(row["inst_vol_pct"]) / 100.0 if pd.notna(row["inst_vol_pct"]) else 0.0))
                c_ivp.number_format = "+0.00%;-0.00%;0.00%"
                c_ivp.alignment = Alignment(horizontal="right", vertical="center")

                c_for = ws.cell(row=r, column=7, value=row["foreign_5d_lots"])
                c_for.number_format = "+#,##0;-#,##0;0"
                c_for.alignment = Alignment(horizontal="right", vertical="center")

                c_tru = ws.cell(row=r, column=8, value=row["trust_5d_lots"])
                c_tru.number_format = "+#,##0;-#,##0;0"
                c_tru.alignment = Alignment(horizontal="right", vertical="center")

                c_v5 = ws.cell(row=r, column=9, value=row["avg5_vol_lots"])
                c_v5.number_format = "#,##0"
                c_v5.alignment = Alignment(horizontal="right", vertical="center")

                c_close = ws.cell(row=r, column=10, value=row["close"])
                c_close.number_format = "#,##0.00"
                c_close.alignment = Alignment(horizontal="right", vertical="center")

                c_ma = ws.cell(row=r, column=11, value=row["ma60"])
                c_ma.number_format = "#,##0.00"
                c_ma.alignment = Alignment(horizontal="right", vertical="center")

                c_bias = ws.cell(row=r, column=12, value=(row["bias_pct"] / 100.0 if pd.notna(row["bias_pct"]) else 0.0))
                c_bias.number_format = "+0.00%;-0.00%;0.00%"
                c_bias.alignment = Alignment(horizontal="right", vertical="center")

                c_rec = ws.cell(row=r, column=13, value=(row["reclaim_pct"] / 100.0 if (pd.notna(row["reclaim_pct"]) and not row["above_ma60"]) else 0.0))
                c_rec.number_format = "0.00%"
                c_rec.alignment = Alignment(horizontal="right", vertical="center")

                ws.cell(row=r, column=14, value=str(row["latest_rev_ym"] or "-")).alignment = Alignment(horizontal="center", vertical="center")

                for c_idx, col_key in [(15, "avg3_yoy"), (16, "m1_yoy"), (17, "cum_yoy")]:
                    v = row[col_key]
                    c_p = ws.cell(row=r, column=c_idx, value=(v / 100.0 if pd.notna(v) else 0.0))
                    c_p.number_format = "+0.00%;-0.00%;0.00%"
                    c_p.alignment = Alignment(horizontal="right", vertical="center")

                ws.cell(row=r, column=18, value=yes_lbl if row["m1_gt_avg3"] else no_lbl).alignment = Alignment(horizontal="center", vertical="center")

                if pd.notna(row["pe_ratio"]) and row["pe_ratio"] is not None:
                    c_pe = ws.cell(row=r, column=19, value=float(row["pe_ratio"]))
                    c_pe.number_format = "0.0"
                    c_pe.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c_pe = ws.cell(row=r, column=19, value=pe_loss_lbl)
                    c_pe.alignment = Alignment(horizontal="center", vertical="center")

                ws.cell(row=r, column=20, value=str(row["diagnosis"])).alignment = Alignment(horizontal="left", vertical="center")

                ws.row_dimensions[r].height = 24
                zebra_fill = PatternFill(start_color="FFFFFF" if idx_r % 2 == 0 else colors["zebra_bg"], end_color="FFFFFF" if idx_r % 2 == 0 else colors["zebra_bg"], fill_type="solid")
                badge_fill = PatternFill(start_color=q_info["bg_color"], end_color=q_info["bg_color"], fill_type="solid")
                both_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

                for col_i in range(1, 21):
                    cell = ws.cell(row=r, column=col_i)
                    cell.border = thin_border
                    if col_i in (4, 20):
                        cell.fill = badge_fill
                        cell.font = Font(name="Microsoft JhengHei", size=10, bold=(col_i == 4), color=q_info["text_color"])
                    elif col_i == 5 and row["chip_tag"] == both_buy_lbl:
                        cell.fill = both_fill
                        cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="1E4620")
                    elif col_i == 6 and row["inst_vol_pct"] > 3.0:
                        cell.fill = both_fill
                        cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="1E4620")
                    else:
                        cell.fill = zebra_fill
                        cell.font = Font(name="Microsoft JhengHei", size=10, bold=(col_i in (2, 6, 15)))

            return start_r + len(df_sub)

        # SHEET 2: Ranked strictly by Institutional Buy % of 5D Volume (Descending)
        ws_watch = wb.create_sheet(title=ecfg["sheet_watchlist"])
        ws_watch.views.sheetView[0].showGridLines = True

        ws_watch.merge_cells("A1:T1")
        ws_watch["A1"].value = ecfg["watchlist_title"]
        ws_watch["A1"].font = Font(name="Microsoft JhengHei", size=14, bold=True, color="FFFFFF")
        ws_watch["A1"].fill = PatternFill(start_color=colors["navy_header"], end_color=colors["navy_header"], fill_type="solid")
        ws_watch["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_watch.row_dimensions[1].height = 36

        df_q1a = df_results[df_results["quad_key"] == "Q1A_SWEET"].sort_values("inst_vol_pct", ascending=False).reset_index(drop=True)
        df_q1b = df_results[df_results["quad_key"] == "Q1B_EXTENDED"].sort_values("inst_vol_pct", ascending=False).reset_index(drop=True)
        df_q2_all = df_results[df_results["quad_key"] == "Q2_VALUE_DIP"].sort_values("inst_vol_pct", ascending=False).reset_index(drop=True)
        df_q2_top = df_q2_all.head(top_n).reset_index(drop=True)

        ws_watch.merge_cells("A3:T3")
        ws_watch["A3"].value = ecfg["sec_q1a_banner"].format(count=len(df_q1a))
        ws_watch["A3"].font = Font(name="Microsoft JhengHei", size=11, bold=True, color="1E4620")
        ws_watch["A3"].fill = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
        ws_watch["A3"].alignment = Alignment(horizontal="left", vertical="center")
        ws_watch.row_dimensions[3].height = 28
        next_r = render_stock_table(ws_watch, 4, df_q1a)

        b1b_r = next_r + 1
        ws_watch.merge_cells(start_row=b1b_r, start_column=1, end_row=b1b_r, end_column=20)
        ws_watch.cell(row=b1b_r, column=1).value = ecfg["sec_q1b_banner"].format(count=len(df_q1b))
        ws_watch.cell(row=b1b_r, column=1).font = Font(name="Microsoft JhengHei", size=11, bold=True, color=colors["green_text"])
        ws_watch.cell(row=b1b_r, column=1).fill = PatternFill(start_color=colors["green_pass"], end_color=colors["green_pass"], fill_type="solid")
        ws_watch.cell(row=b1b_r, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws_watch.row_dimensions[b1b_r].height = 28
        next_r2 = render_stock_table(ws_watch, b1b_r + 1, df_q1b)

        q2_banner_r = next_r2 + 1
        ws_watch.merge_cells(start_row=q2_banner_r, start_column=1, end_row=q2_banner_r, end_column=20)
        ws_watch.cell(row=q2_banner_r, column=1).value = ecfg["sec_q2_banner"].format(top_n=len(df_q2_top), total_q2=len(df_q2_all))
        ws_watch.cell(row=q2_banner_r, column=1).font = Font(name="Microsoft JhengHei", size=11, bold=True, color=colors["warn_text"])
        ws_watch.cell(row=q2_banner_r, column=1).fill = PatternFill(start_color=colors["warn_bg"], end_color=colors["warn_bg"], fill_type="solid")
        ws_watch.cell(row=q2_banner_r, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws_watch.row_dimensions[q2_banner_r].height = 28
        render_stock_table(ws_watch, q2_banner_r + 1, df_q2_top)
        ws_watch.freeze_panes = "G5"

        # SHEET 3: Full 98-Stock Scan sorted by Quadrant & Institutional Buy %
        ws_all = wb.create_sheet(title=ecfg["sheet_all"])
        ws_all.views.sheetView[0].showGridLines = True

        ws_all.merge_cells("A1:T1")
        ws_all["A1"].value = ecfg["all_title"]
        ws_all["A1"].font = Font(name="Microsoft JhengHei", size=14, bold=True, color="FFFFFF")
        ws_all["A1"].fill = PatternFill(start_color=colors["navy_header"], end_color=colors["navy_header"], fill_type="solid")
        ws_all["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_all.row_dimensions[1].height = 34

        df_sorted_all = df_results.sort_values(["quad_label", "inst_vol_pct"], ascending=[True, False]).reset_index(drop=True)
        render_stock_table(ws_all, 3, df_sorted_all)
        ws_all.freeze_panes = "G4"
        ws_all.auto_filter.ref = f"A3:T{ws_all.max_row}"

        col_widths_stock = [9, 13, 12, 21, 15, 18, 14, 14, 13, 11, 15, 11, 12, 11, 14, 14, 13, 14, 12, 58]
        for ws in [ws_watch, ws_all]:
            for idx_col, w_val in enumerate(col_widths_stock, 1):
                ws.column_dimensions[get_column_letter(idx_col)].width = w_val

        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        wb.save(output_path)
    finally:
        if wb is not None:
            wb.close()
        gc.collect()


def build_markdown_report(output_path, config, df_results, meta_dates, run_date_str):
    tpl = config["markdown_templates"]
    quads = config["quadrants"]

    regime_text, _, _ = get_market_regime_text(df_results, config)
    total_n = len(df_results)

    fmt_kwargs = {
        "project_name": config["project_name"],
        "version": config["version"],
        "run_date": run_date_str,
        "price_date": meta_dates["price_date"],
        "rev_ym": meta_dates["rev_ym"],
        "inst_date": meta_dates["inst_date"],
        "val_date": meta_dates["val_date"],
    }

    md_lines = [
        tpl["report_title"],
        "",
        tpl["meta_project"].format(**fmt_kwargs),
        tpl["meta_version"].format(**fmt_kwargs),
        tpl["meta_date"].format(**fmt_kwargs),
        tpl["meta_cutoff"].format(**fmt_kwargs),
        "",
        "---",
        "",
        tpl["sec1_title"],
        "",
        f"> **{regime_text}**",
        "",
        "---",
        "",
        tpl["sec2_title"],
        "",
        tpl["quad_table_head"],
        tpl["quad_table_sep"],
    ]

    unit_stocks = tpl["unit_stocks"]
    unit_lots = tpl["unit_lots"]
    for q_k in ["Q1A_SWEET", "Q1B_EXTENDED", "Q2_VALUE_DIP", "Q3_TREND_HOLD", "Q4_TECH_ONLY", "Q5_AVOID"]:
        q_info = quads[q_k]
        cnt = int((df_results["quad_key"] == q_k).sum())
        pct = (cnt / total_n * 100.0) if total_n > 0 else 0.0
        md_lines.append(
            f"| **{q_info['label']}** | **{cnt} {unit_stocks}** | {pct:.1f}% | {q_info['condition_desc']} | {q_info['action']} |"
        )

    # Section 3: Above-MA60 Anti-Trap Qualified Table (sorted by inst_vol_pct desc)
    df_top = df_results[df_results["quad_key"].isin(["Q1A_SWEET", "Q1B_EXTENDED"])].sort_values("inst_vol_pct", ascending=False).reset_index(drop=True)
    md_lines.extend(["", "---", "", tpl["sec3_core_title"], ""])
    if df_top.empty:
        md_lines.append(tpl["empty_section_note"])
    else:
        md_lines.extend([tpl["core_table_head"], tpl["core_table_sep"]])
        for _, r in df_top.iterrows():
            md_lines.append(
                f"| {r['code']} | **{r['name']}** | {r['latest_rev_ym']} | +{r['avg3_yoy']:.2f}% | +{r['cum_yoy']:.2f}% | {r['foreign_5d_lots']:+,.0f}{unit_lots} | {r['trust_5d_lots']:+,.0f}{unit_lots} | **{r['inst_vol_pct']:.2f}%** | {r['avg5_vol_lots']:,.0f}{unit_lots} | {r['close']:,.1f} / {r['ma60']:,.1f} ({r['bias_pct']:+.1f}%) | {r['quad_label']} |"
            )

    # Section 4: Below-MA60 Institutional Accumulation Pool (sorted by inst_vol_pct desc)
    df_q2 = df_results[df_results["quad_key"] == "Q2_VALUE_DIP"].sort_values("inst_vol_pct", ascending=False).reset_index(drop=True)
    md_lines.extend(["", "---", "", tpl["sec4_title"], "", tpl["sec4_intro"], ""])
    if df_q2.empty:
        md_lines.append(tpl["empty_section_note"])
    else:
        md_lines.extend([tpl["core_table_head"], tpl["core_table_sep"]])
        for _, r in df_q2.iterrows():
            md_lines.append(
                f"| {r['code']} | **{r['name']}** | {r['latest_rev_ym']} | +{r['avg3_yoy']:.2f}% | +{r['cum_yoy']:.2f}% | {r['foreign_5d_lots']:+,.0f}{unit_lots} | {r['trust_5d_lots']:+,.0f}{unit_lots} | **{r['inst_vol_pct']:.2f}%** | {r['avg5_vol_lots']:,.0f}{unit_lots} | {r['close']:,.1f} / {r['ma60']:,.1f} ({r['bias_pct']:+.1f}%) | {r['quad_label']} |"
            )

    md_lines.extend(["", "---", "", tpl["sec5_title"]])
    for d_line in tpl["disclaimers"]:
        md_lines.append(d_line)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(md_lines) + "\n")


def main():
    parser = argparse.ArgumentParser(description="Taiwan Stock Screening V08")
    parser.add_argument("--cloud-out", type=str, default=None, help="Output path for AES-256 encrypted cloud HTML")
    args = parser.parse_args()

    script_dir = get_script_dir()
    root_dir = get_root_dir(script_dir)
    config = load_json_config(root_dir, script_dir)
    html_template = load_html_template(root_dir, script_dir)

    now_dt = datetime.now()
    run_date_str = now_dt.strftime("%Y-%m-%d")
    params = config["parameters"]

    rev_start_str = (now_dt - timedelta(days=int(params.get("lookback_revenue_days", 800)))).strftime("%Y-%m-%d")
    price_start_str = (now_dt - timedelta(days=int(params.get("lookback_price_days", 200)))).strftime("%Y-%m-%d")
    inst_start_str = (now_dt - timedelta(days=int(params.get("lookback_foreign_days", 40)))).strftime("%Y-%m-%d")
    foreign_days = int(params.get("foreign_days", 5))

    universe = config["stock_universe"]
    codes = [item["code"] for item in universe]

    print(f"[V08] Starting anti-trap institutional screening on {run_date_str} for {len(universe)} targets...")
    t0 = time.time()

    from FinMind.data import DataLoader
    dl = DataLoader()

    print("[V08] Step 1/4: Fetching official TWSE/TPEX PE ratio & Dividend Yield...")
    val_map_all, val_date_str = fetch_official_valuations()

    print("[V08] Step 2/4: Fetching official MOPS restated monthly revenue, YoY%, and YTD Cumulative YoY%...")
    rev_map_all = fetch_official_3m_revenues(codes, dl, rev_start_str, params)

    print("[V08] Step 3/4: Batch fetching unadjusted daily prices, MA60, MA10, and date-indexed volumes...")
    price_map = batch_fetch_prices_and_volumes(codes, params, dl, price_start_str)

    print("[V08] Step 4/4: Fetching 5D Foreign + Investment Trust net buy flows...")
    inst_map_all = {}
    with ThreadPoolExecutor(max_workers=8) as executor:
        futures = [
            executor.submit(fetch_stock_institutional_flows, dl, c, inst_start_str, foreign_days)
            for c in codes
        ]
        for fut in as_completed(futures):
            c_id, f_res = fut.result()
            inst_map_all[c_id] = f_res

    results = []
    for item in universe:
        c = item["code"]
        p_res = price_map[c]
        r_res = rev_map_all[c]
        f_res = inst_map_all[c]
        v_res = val_map_all.get(c, {"pe": None, "dividend_yield": 0.0})

        # Date-aligned 5D volume calculation
        vol_by_dt = p_res["vol_by_date"]
        aligned_vols = [vol_by_dt[d] for d in f_res["last_dates"] if d in vol_by_dt]
        if len(aligned_vols) >= 4:
            vol_5d_lots = sum(aligned_vols) * (float(foreign_days) / len(aligned_vols))
        else:
            vol_5d_lots = p_res["tail5_vol_lots"]

        avg5_vol_lots = vol_5d_lots / float(foreign_days) if foreign_days > 0 else 0.0
        close_p = p_res["close"] or 0.0
        avg5_turnover_yi = (avg5_vol_lots * 1000.0 * close_p) / 1e8
        inst_vol_pct = (f_res["inst_5d_lots"] / vol_5d_lots * 100.0) if vol_5d_lots > 0 else 0.0

        q_key, q_label, chip_tag, chip_pass, liq_pass, diag = classify_and_diagnose(
            p_res, r_res, f_res, inst_vol_pct, avg5_vol_lots, avg5_turnover_yi, config
        )
        both_buy = bool(f_res["foreign_5d_lots"] > 0 and f_res["trust_5d_lots"] > 0)

        results.append({
            "code": c,
            "name": item["name"],
            "sector": item["sector"],
            "quad_key": q_key,
            "quad_label": q_label,
            "chip_tag": chip_tag,
            "both_buy": both_buy,
            "fund_pass": r_res["fund_pass"],
            "chip_pass": chip_pass,
            "liq_pass": liq_pass,
            "diagnosis": diag,
            "close": p_res["close"],
            "ma60": p_res["ma60"],
            "ma10": p_res["ma10"],
            "bias_pct": p_res["bias_pct"],
            "reclaim_pct": p_res["reclaim_pct"],
            "vol_ratio": p_res["vol_ratio"],
            "avg5_vol_lots": avg5_vol_lots,
            "avg5_turnover_yi": avg5_turnover_yi,
            "inst_vol_pct": inst_vol_pct,
            "above_ma60": p_res["above_ma60"],
            "price_date": p_res["price_date"],
            "latest_rev_ym": r_res["latest_rev_ym"],
            "m3_yoy": r_res["m3_yoy"],
            "m2_yoy": r_res["m2_yoy"],
            "m1_yoy": r_res["m1_yoy"],
            "avg3_yoy": r_res["avg3_yoy"],
            "cum_yoy": r_res["cum_yoy"],
            "m1_gt_avg3": r_res["m1_gt_avg3"],
            "consecutive_pos": r_res["consecutive_pos"],
            "rev_source": r_res["source"],
            "foreign_5d_lots": f_res["foreign_5d_lots"],
            "trust_5d_lots": f_res["trust_5d_lots"],
            "inst_5d_lots": f_res["inst_5d_lots"],
            "inst_date": f_res["inst_date"],
            "pe_ratio": v_res["pe"],
            "dividend_yield": v_res["dividend_yield"],
        })

    df_results = pd.DataFrame(results)
    valid_p_dates = df_results["price_date"].dropna()
    valid_r_yms = df_results["latest_rev_ym"].dropna().unique().tolist()
    valid_i_dates = df_results["inst_date"].dropna()

    rev_ym_display = " ~ ".join(sorted(valid_r_yms)) if valid_r_yms else "N/A"
    meta_dates = {
        "price_date": str(valid_p_dates.mode().iloc[0]) if not valid_p_dates.empty else run_date_str,
        "rev_ym": rev_ym_display,
        "inst_date": str(valid_i_dates.mode().iloc[0]) if not valid_i_dates.empty else "N/A",
        "val_date": val_date_str,
    }

    t1 = time.time()
    print(f"[V08] Completed data scan in {t1 - t0:.2f}s.")
    print("[V08] Quadrant Breakdown:")
    print(df_results["quad_label"].value_counts().to_string())

    if args.cloud_out:
        cloud_pwd = os.environ.get("DASHBOARD_PASSWORD", "").strip()
        if len(cloud_pwd) < 4:
            raise RuntimeError("SECURITY BLOCK: DASHBOARD_PASSWORD environment variable (min 4 chars) is required for --cloud-out!")
        build_html_dashboard(
            output_path=args.cloud_out,
            html_template=html_template,
            df_results=df_results,
            meta_dates=meta_dates,
            seed_portfolio=[],
            encrypt_pwd=cloud_pwd,
        )
        print(f"[V08] Generated AES-256-GCM encrypted cloud dashboard at: {args.cloud_out}")
        return

    ver = config["version"]
    ver_folder = config.get("version_folder_name", f"{ver}_Release")
    private_portfolio = load_private_portfolio(root_dir)

    reports_dir = os.path.join(root_dir, "Reports")
    excel_report_path = os.path.join(reports_dir, f"Stock_Screening_Report_{ver}.xlsx")
    html_report_path = os.path.join(reports_dir, f"Stock_Screening_Report_{ver}.html")

    build_excel_report(excel_report_path, config, df_results, meta_dates)
    build_html_dashboard(
        output_path=html_report_path,
        html_template=html_template,
        df_results=df_results,
        meta_dates=meta_dates,
        seed_portfolio=private_portfolio,
        encrypt_pwd=None,
    )

    ver_dir = os.path.join(root_dir, "System", "02_Versions", ver_folder)
    os.makedirs(ver_dir, exist_ok=True)
    md_ver_path = os.path.join(ver_dir, f"Stock_Screening_Report_{ver}.md")
    build_markdown_report(md_ver_path, config, df_results, meta_dates, run_date_str)

    shutil.copy2(excel_report_path, os.path.join(ver_dir, f"Stock_Screening_Report_{ver}.xlsx"))
    shutil.copy2(html_report_path, os.path.join(ver_dir, f"Stock_Screening_Report_{ver}.html"))

    cfg_src = os.path.join(root_dir, "System", "01_Configs", f"data_{ver}.json")
    doc_src = os.path.join(root_dir, "System", "03_Docs", f"Logic_{ver}.md")
    scr_src = os.path.abspath(__file__)

    if os.path.exists(cfg_src):
        shutil.copy2(cfg_src, os.path.join(ver_dir, f"data_{ver}.json"))
    if os.path.exists(doc_src):
        shutil.copy2(doc_src, os.path.join(ver_dir, f"Logic_{ver}.md"))
    if os.path.exists(scr_src) and os.path.abspath(scr_src) != os.path.abspath(os.path.join(ver_dir, f"Script_{ver}.py")):
        shutil.copy2(scr_src, os.path.join(ver_dir, f"Script_{ver}.py"))

    # Sync sanitized public files to System/04_CloudDeploy (remove old version scripts/configs)
    cloud_dir = os.path.join(root_dir, "System", "04_CloudDeploy")
    if os.path.isdir(cloud_dir):
        for old_fn in os.listdir(cloud_dir):
            if old_fn.startswith("Script_V") or old_fn.startswith("data_V"):
                try:
                    os.remove(os.path.join(cloud_dir, old_fn))
                except Exception:
                    pass
        shutil.copy2(scr_src, os.path.join(cloud_dir, f"Script_{ver}.py"))
        if os.path.exists(cfg_src):
            shutil.copy2(cfg_src, os.path.join(cloud_dir, f"data_{ver}.json"))
        tpl_src = os.path.join(root_dir, "System", "01_Configs", "dashboard_template.html")
        if os.path.exists(tpl_src):
            shutil.copy2(tpl_src, os.path.join(cloud_dir, "dashboard_template.html"))

    print(f"[V08] Saved Excel & Visual HTML reports to: {reports_dir}")
    print(f"[V08] Archived full V08 bundle to: {ver_dir}")


if __name__ == "__main__":
    main()
