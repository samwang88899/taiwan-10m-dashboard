# -*- coding: utf-8 -*-
import os, math, subprocess
from datetime import datetime, timedelta
from io import StringIO

import requests
import pandas as pd
import numpy as np
from openpyxl import Workbook

TOTAL_CAPITAL = 10_000_000
TARGET_CAPITAL = 50_000_000

GITHUB_AUTO_PUSH = True
GIT_COMMIT_MESSAGE = "daily update"

REPORT_XLSX = "Real_Portfolio_Report.xlsx"
DASHBOARD_HTML = "dashboard.html"

T86 = "https://www.twse.com.tw/rwd/zh/fund/T86"
DAY_ALL = "https://www.twse.com.tw/exchangeReport/STOCK_DAY_ALL"
STOCK_DAY = "https://www.twse.com.tw/exchangeReport/STOCK_DAY"
MI_INDEX = "https://www.twse.com.tw/exchangeReport/MI_INDEX"

def clean_int(x):
    try: return int(str(x).replace(",", "").strip())
    except: return 0

def clean_float(x):
    try: return float(str(x).replace(",", "").strip())
    except: return np.nan

def safe_get(url, params=None, timeout=20):
    try:
        r = requests.get(url, params=params, timeout=timeout)
        r.raise_for_status()
        return r
    except:
        return None

def fetch_chip(date_yyyymmdd):
    r = safe_get(T86, params={"response":"json","date":date_yyyymmdd,"selectType":"ALL"})
    if r is None: return None
    try:
        j = r.json()
        if j.get("stat") != "OK": return None
        df = pd.DataFrame(j["data"], columns=j["fields"])
        df["外資"] = df["外陸資買賣超股數(不含外資自營商)"].map(clean_int)/1000.0
        df["投信"] = df["投信買賣超股數"].map(clean_int)/1000.0
        return df[["證券代號","證券名稱","外資","投信"]]
    except:
        return None

def fetch_volume(date_yyyymmdd):
    r = safe_get(DAY_ALL, params={"response":"open_data","date":date_yyyymmdd})
    if r is None: return None
    try:
        df = pd.read_csv(StringIO(r.text))
        if "證券代號" not in df.columns: return None
        df["成交量"] = df["成交股數"].map(clean_int)
        return df[["證券代號","成交量"]]
    except:
        return None

def fetch_stock_prices(stock_no, date_yyyymmdd=None):
    params={"response":"json","stockNo":stock_no}
    if date_yyyymmdd: params["date"]=date_yyyymmdd
    r = safe_get(STOCK_DAY, params=params)
    if r is None: return None
    try:
        j = r.json()
        if j.get("stat") != "OK": return None
        df = pd.DataFrame(j["data"], columns=j["fields"])
        if "收盤價" not in df.columns: return None
        df["收盤價"] = df["收盤價"].map(clean_float)
        return df
    except:
        return None

def get_market_trend(date_yyyymmdd):
    r = safe_get(MI_INDEX, params={"response":"json","date":date_yyyymmdd,"type":"MS"})
    if r is None: return "UNKNOWN"
    try:
        j = r.json()
        data = fields = None
        for dk, fk in [("data9","fields9"),("data1","fields1")]:
            if dk in j and fk in j and j.get(dk):
                data=j[dk]; fields=j[fk]; break
        if data is None: return "UNKNOWN"
        df = pd.DataFrame(data, columns=fields)
        col = None
        for c in ["收盤指數","收盤價","指數"]:
            if c in df.columns:
                col=c; break
        if col is None: return "UNKNOWN"
        s = df[col].map(clean_float).dropna()
        if len(s)==0: return "UNKNOWN"
        last = float(s.iloc[-1])
        ma = float(s.tail(min(20,len(s))).mean())
        return "BULL" if last >= ma else "BEAR"
    except:
        return "UNKNOWN"

def market_temperature(df):
    if df is None or len(df)==0: return 0
    score = 0.0
    score += len(df[df["外資"]>1000]) * 2.0
    score += len(df[df["投信"]>300]) * 1.5
    score += len(df[df["成交量"]>8_000_000]) * 1.0
    return int(max(0, min(100, score)))

def dynamic_allocation(trend, temp):
    if trend == "BULL" and temp >= 70: return 0.4, 0.6
    if trend == "BULL" and 40 <= temp < 70: return 0.5, 0.5
    return 0.7, 0.3

def pick_candidates(df, mode="growth"):
    if df is None or len(df)==0: return df
    if mode=="growth":
        c = df[(df["外資"]>800) & (df["成交量"]>8_000_000)].copy()
        return c.sort_values(["外資","成交量"], ascending=False).head(10)
    if mode=="stable":
        c = df[(df["外資"]>300) & (df["投信"]>200) & (df["成交量"]>3_000_000)].copy()
        return c.sort_values(["投信","外資"], ascending=False).head(10)
    return df.head(10)

def backtest_simple(stock_list, hold_days=5):
    rets=[]
    for s in stock_list:
        dfp = fetch_stock_prices(s)
        if dfp is None: continue
        closes = dfp["收盤價"].dropna()
        if len(closes) < (hold_days+2): continue
        buy = float(closes.iloc[-hold_days-1])
        sell = float(closes.iloc[-1])
        if buy<=0 or math.isnan(buy) or math.isnan(sell): continue
        rets.append((sell-buy)/buy*100.0)
    if len(rets)==0: return None
    win = sum(1 for r in rets if r>0)/len(rets)*100.0
    return round(win,2), round(float(np.mean(rets)),2), round(float(np.min(rets)),2), len(rets)

def generate_dashboard(trend, temp, quant_ratio, manual_ratio, note, capital_progress):
    html = f"""<!doctype html><html lang="zh-Hant"><head>
<meta charset="utf-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>10M → 50M Dashboard</title>
<style>
body{{font-family:Arial,"Microsoft JhengHei",sans-serif;background:#0f172a;color:#e5e7eb;margin:0}}
header{{padding:16px 18px;background:#111827;position:sticky;top:0}}
h1{{margin:0;font-size:18px}}
.grid{{display:grid;grid-template-columns:1fr;gap:12px;padding:14px 14px 28px}}
.card{{background:#111827;border:1px solid #1f2937;border-radius:16px;padding:14px;box-shadow:0 6px 18px rgba(0,0,0,.25)}}
.k{{font-size:12px;opacity:.8}} .v{{font-size:22px;margin-top:6px}}
.bar{{height:10px;background:#1f2937;border-radius:999px;overflow:hidden;margin-top:10px}}
.bar>div{{height:100%;background:#22c55e;width:{max(0,min(100,capital_progress))}%}}
.row{{display:flex;justify-content:space-between;gap:10px;margin-top:8px}}
.pill{{padding:6px 10px;border-radius:999px;background:#0b1220;border:1px solid #243044;font-size:12px}}
.small{{font-size:12px;opacity:.75;line-height:1.45}}
</style></head><body>
<header><h1>10M → 50M 監控儀表板</h1></header>
<div class="grid">
  <div class="card"><div class="k">市場狀態</div><div class="v">{trend}</div><div class="small">{note}</div></div>
  <div class="card"><div class="k">風險溫度（0~100）</div><div class="v">{temp}</div>
    <div class="row"><div class="pill">量化：{int(quant_ratio*100)}%</div><div class="pill">人工：{int(manual_ratio*100)}%</div></div>
  </div>
  <div class="card"><div class="k">5 倍目標進度</div><div class="v">{capital_progress:.2f}%</div>
    <div class="bar"><div></div></div>
    <div class="small">以 {TARGET_CAPITAL:,} 為 100%（此為進度顯示）。</div>
  </div>
</div></body></html>"""
    with open(DASHBOARD_HTML, "w", encoding="utf-8") as f:
        f.write(html)

def write_report(date_str, trend, temp, quant_ratio, manual_ratio, growth_df, stable_df, g_stats, s_stats, note):
    wb = Workbook()
    ws = wb.active
    ws.title = "Portfolio"
    ws.append(["日期", date_str])
    ws.append(["市場趨勢", trend])
    ws.append(["風險溫度", temp])
    ws.append(["量化比例", quant_ratio])
    ws.append(["人工比例", manual_ratio])
    ws.append(["總資金", TOTAL_CAPITAL])
    ws.append(["目標資金", TARGET_CAPITAL])
    ws.append(["備註", note])
    ws.append([])
    ws.append(["類型","勝率%","平均報酬%","最大單筆虧損%","樣本數"])
    ws.append(["成長型(短波段)", *(g_stats if g_stats else ("N/A","N/A","N/A",0))])
    ws.append(["穩定型(防守/趨勢)", *(s_stats if s_stats else ("N/A","N/A","N/A",0))])
    ws.append([])

    ws.append(["成長型候選 Top10"])
    ws.append(["代號","名稱","外資(張)","投信(張)","成交量"])
    if growth_df is not None and len(growth_df)>0:
        for _, r in growth_df.iterrows():
            ws.append([r["證券代號"], r["證券名稱"], float(r["外資"]), float(r["投信"]), int(r["成交量"])])
    else:
        ws.append(["(無資料或條件未達)","","","",""])

    ws.append([])
    ws.append(["穩定型候選 Top10"])
    ws.append(["代號","名稱","外資(張)","投信(張)","成交量"])
    if stable_df is not None and len(stable_df)>0:
        for _, r in stable_df.iterrows():
            ws.append([r["證券代號"], r["證券名稱"], float(r["外資"]), float(r["投信"]), int(r["成交量"])])
    else:
        ws.append(["(無資料或條件未達)","","","",""])

    wb.save(REPORT_XLSX)

def is_git_repo():
    return os.path.isdir(".git")

def run_cmd(cmd):
    p = subprocess.run(cmd, shell=True, check=False, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
    return p.returncode, p.stdout

def auto_push():
    if not GITHUB_AUTO_PUSH: return "GITHUB_AUTO_PUSH=False，略過"
    if not is_git_repo(): return "不是 git repo（沒有 .git），略過"
    _, o1 = run_cmd("git add .")
    _, o2 = run_cmd(f'git commit -m "{GIT_COMMIT_MESSAGE}"')
    _, o3 = run_cmd("git push")
    return (o1 + "\n" + o2 + "\n" + o3).strip()

def latest_trade_date(back_days=14):
    today = datetime.now()
    for i in range(0, back_days):
        d = (today - timedelta(days=i)).strftime("%Y%m%d")
        if fetch_chip(d) is not None:
            return d
    return today.strftime("%Y%m%d")

def main():
    date_str = latest_trade_date()
    chip = fetch_chip(date_str)
    vol = fetch_volume(date_str)

    note = ""
    if chip is None or vol is None:
        note = "⚠ 交易所資料取得失敗：可能非交易日/網站維護/網路限制。已輸出空白報表供檢查。"
        df = pd.DataFrame(columns=["證券代號","證券名稱","外資","投信","成交量"])
    else:
        df = chip.merge(vol, on="證券代號", how="inner")

    trend = get_market_trend(date_str)
    temp = market_temperature(df)
    quant_ratio, manual_ratio = dynamic_allocation(trend, temp)

    growth_df = pick_candidates(df, "growth")
    stable_df = pick_candidates(df, "stable")

    g_stats = backtest_simple(growth_df["證券代號"].tolist(), hold_days=5) if growth_df is not None and len(growth_df)>0 else None
    s_stats = backtest_simple(stable_df["證券代號"].tolist(), hold_days=20) if stable_df is not None and len(stable_df)>0 else None

    capital_progress = (TOTAL_CAPITAL / TARGET_CAPITAL) * 100.0
    generate_dashboard(trend, temp, quant_ratio, manual_ratio, note, capital_progress)
    write_report(date_str, trend, temp, quant_ratio, manual_ratio, growth_df, stable_df, g_stats, s_stats, note)

    print("✅ 已生成：", REPORT_XLSX, "與", DASHBOARD_HTML)
    print(auto_push())

if __name__ == "__main__":
    main()
