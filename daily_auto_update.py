import json
import os
import sys
import warnings
from datetime import datetime
import numpy as np
import pandas as pd
from openpyxl.utils import get_column_letter
from sklearn.linear_model import LogisticRegression, Ridge
from sklearn.preprocessing import StandardScaler
import yfinance as yf

warnings.filterwarnings("ignore")

base_dir = os.path.dirname(os.path.abspath(__file__))
file_g7 = os.path.join(base_dir, "Taiwan_G7_Analysis_1999_2026.xlsx")
file_oil = os.path.join(base_dir, "分析石油波動性預測台股_G7熊市.xlsx")
daily_excel_path = os.path.join(base_dir, "台股與G7每日開盤收盤資料庫.xlsx")
state_json_path = os.path.join(base_dir, "market_sync_timestamps.json")
output_html = os.path.join(base_dir, "台股與G7量化預測與歷史回測互動網頁.html")

if not os.path.exists(file_g7) or not os.path.exists(file_oil):
  raise FileNotFoundError(
      "找不到基礎月頻 Excel 檔案，請確認兩份 Excel 皆在 CMD板股市資料 資料夾內！"
  )

# 定義各市場代碼與所屬時區群組
MARKET_CONFIG = {
    "Taiwan_TAIEX": {
        "sym": "^TWII",
        "name": "台灣加權 (TAIEX)",
        "group": "TW",
        "close_cst": "13:30",
    },
    "Japan_Nikkei225": {
        "sym": "^N225",
        "name": "日本日經225 (Nikkei)",
        "group": "JP",
        "close_cst": "14:30",
    },
    "UK_FTSE100": {
        "sym": "^FTSE",
        "name": "英國富時100 (FTSE 100)",
        "group": "EU",
        "close_cst": "00:30",
    },
    "Germany_DAX": {
        "sym": "^GDAXI",
        "name": "德國DAX (DAX)",
        "group": "EU",
        "close_cst": "00:30",
    },
    "France_CAC40": {
        "sym": "^FCHI",
        "name": "法國CAC40 (CAC 40)",
        "group": "EU",
        "close_cst": "00:30",
    },
    "Italy_FTSEMIB": {
        "sym": "FTSEMIB.MI",
        "name": "義大利MIB (FTSE MIB)",
        "group": "EU",
        "close_cst": "00:30",
    },
    "US_SP500": {
        "sym": "^GSPC",
        "name": "美國標普500 (S&P 500)",
        "group": "US",
        "close_cst": "05:00",
    },
    "Canada_TSX": {
        "sym": "^GSPTSE",
        "name": "加拿大TSX (S&P/TSX)",
        "group": "US",
        "close_cst": "05:00",
    },
}

COMMODITY_CONFIG = {
    "WTI_Crude": {"sym": "CL=F", "group": "US"},
    "CBOE_OVX": {"sym": "^OVX", "group": "US"},
}

countries = [
    "Taiwan_TAIEX",
    "US_SP500",
    "Japan_Nikkei225",
    "UK_FTSE100",
    "Germany_DAX",
    "France_CAC40",
    "Canada_TSX",
    "Italy_FTSEMIB",
]

# 接收命令列參數：ALL（全部） / TW（台股） / JP（日股） / EU（歐股四國） / US（美加與原油）
target_group = sys.argv[1].upper() if len(sys.argv) > 1 else "ALL"
now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
print(
    f"[{now_str}] 啟動分時段盤後自動更新任務 | 目標區域群組：{target_group}"
)

# 1. 讀取既有的每日開收盤 Excel 與個別市場更新時間紀錄（若尚未建立則初始化）
if os.path.exists(daily_excel_path):
  daily_open_df = pd.read_excel(
      daily_excel_path, sheet_name="3_各國每日開盤價序列", index_col=0
  )
  daily_close_df = pd.read_excel(
      daily_excel_path, sheet_name="4_各國每日收盤價序列", index_col=0
  )
  daily_open_df.index = daily_open_df.index.astype(str)
  daily_close_df.index = daily_close_df.index.astype(str)
else:
  daily_open_df = pd.DataFrame()
  daily_close_df = pd.DataFrame()

if os.path.exists(state_json_path):
  with open(state_json_path, "r", encoding="utf-8") as f:
    sync_timestamps = json.load(f)
else:
  sync_timestamps = {
      k: "尚未單獨同步"
      for k in list(MARKET_CONFIG.keys()) + list(COMMODITY_CONFIG.keys())
  }

# 2. 篩選本次排程時段需要抓取的標的
symbols_to_fetch = {}
for k, info in MARKET_CONFIG.items():
  if target_group in ["ALL", info["group"]]:
    symbols_to_fetch[k] = info["sym"]
for k, info in COMMODITY_CONFIG.items():
  if target_group in ["ALL", info["group"]]:
    symbols_to_fetch[k] = info["sym"]

if not symbols_to_fetch:
  raise ValueError(f"無效的區域代碼：{target_group}，請使用 ALL, TW, JP, EU, US")

print(f"本次排程抓取標的：{list(symbols_to_fetch.keys())}")
raw_daily = yf.download(
    list(symbols_to_fetch.values()),
    period="180d",
    interval="1d",
    progress=False,
)

for key, sym in symbols_to_fetch.items():
  try:
    if len(symbols_to_fetch) == 1:
      o_s = raw_daily["Open"].dropna()
      c_s = raw_daily["Close"].dropna()
    else:
      o_s = raw_daily["Open"][sym].dropna()
      c_s = raw_daily["Close"][sym].dropna()
    o_s.index = pd.to_datetime(o_s.index).strftime("%Y-%m-%d")
    c_s.index = pd.to_datetime(c_s.index).strftime("%Y-%m-%d")

    # 局部更新該市場的開盤與收盤欄位，不動到其他時區國家的歷史欄位
    daily_open_df = daily_open_df.reindex(daily_open_df.index.union(o_s.index))
    daily_close_df = daily_close_df.reindex(
        daily_close_df.index.union(c_s.index)
    )
    daily_open_df.loc[o_s.index, key] = o_s
    daily_close_df.loc[c_s.index, key] = c_s
    sync_timestamps[key] = f"{now_str} (最新日:{c_s.index[-1]})"
  except Exception as e:
    print(f"警告：抓取 {key} ({sym}) 時發生異常：{e}")

daily_open_df = daily_open_df.sort_index().ffill()
daily_close_df = daily_close_df.sort_index().ffill()

with open(state_json_path, "w", encoding="utf-8") as f:
  json.dump(sync_timestamps, f, ensure_ascii=False, indent=2)

# 3. 寫入並更新《台股與G7每日開盤收盤資料庫.xlsx》
latest_summary_rows = []
for c in countries:
  c_open = float(daily_open_df[c].dropna().iloc[-1])
  c_close = float(daily_close_df[c].dropna().iloc[-1])
  prev_close = float(daily_close_df[c].dropna().iloc[-2])
  c_date = daily_close_df[c].dropna().index[-1]
  day_chg_pct = ((c_close - prev_close) / prev_close) * 100
  intraday_pct = ((c_close - c_open) / c_open) * 100
  latest_summary_rows.append({
      "市場名稱": MARKET_CONFIG[c]["name"],
      "當地收盤(台灣時間)": MARKET_CONFIG[c]["close_cst"],
      "最新收盤交易日": c_date,
      "當日開盤價 (Open)": round(c_open, 2),
      "當日收盤價 (Close)": round(c_close, 2),
      "單日漲跌幅 (%)": round(day_chg_pct, 2),
      "盤中開收振幅 (%)": round(intraday_pct, 2),
      "系統最後抓取時間": sync_timestamps.get(c, now_str),
  })

latest_daily_summary = pd.DataFrame(latest_summary_rows)

combined_oc = pd.DataFrame(index=daily_close_df.index)
for c in countries:
  short_n = MARKET_CONFIG[c]["name"].split(" ")[0]
  combined_oc[f"{short_n}_開盤"] = daily_open_df[c].round(2)
  combined_oc[f"{short_n}_收盤"] = daily_close_df[c].round(2)
if "WTI_Crude" in daily_close_df.columns:
  combined_oc["WTI原油_收盤"] = daily_close_df["WTI_Crude"].round(2)
if "CBOE_OVX" in daily_close_df.columns:
  combined_oc["CBOE_OVX_收盤"] = daily_close_df["CBOE_OVX"].round(2)

all_cols_keep = countries + [
    col for col in ["WTI_Crude", "CBOE_OVX"] if col in daily_close_df.columns
]

with pd.ExcelWriter(daily_excel_path, engine="openpyxl") as writer:
  latest_daily_summary.to_excel(
      writer, sheet_name="1_最新交易日開收盤總覽", index=False
  )
  combined_oc.sort_index(ascending=False).to_excel(
      writer, sheet_name="2_每日開盤與收盤明細(近半年)"
  )
  daily_open_df[all_cols_keep].round(2).sort_index(ascending=False).to_excel(
      writer, sheet_name="3_各國每日開盤價序列"
  )
  daily_close_df[all_cols_keep].round(2).sort_index(ascending=False).to_excel(
      writer, sheet_name="4_各國每日收盤價序列"
  )

  for sheet_name in writer.sheets:
    ws = writer.sheets[sheet_name]
    for col in ws.columns:
      max_len = max(
          (len(str(cell.value)) for cell in col if cell.value is not None),
          default=10,
      )
      ws.column_dimensions[get_column_letter(col[0].column)].width = max(
          max_len * 1.35 + 4, 14
      )

print(f"已更新每日開盤收盤 Excel 資料庫：{daily_excel_path}")

# 4. 重新訓練計量模型並同步刷新網頁儀表板
stats_df = pd.read_excel(file_g7, sheet_name="1_年化風險報酬統計表", index_col=0)
corr_df = pd.read_excel(file_g7, sheet_name="2_月報酬相關係數矩陣", index_col=0)
close_df = pd.read_excel(
    file_g7, sheet_name="5_月底收盤指數(至2026-10)", index_col=0
)
oil_seq = pd.read_excel(
    file_oil, sheet_name="2_石油波動與各國熊市序列", index_col=0
)

close_df.index = close_df.index.astype(str).str[:7]
oil_seq.index = oil_seq.index.astype(str).str[:7]
master_df = close_df.join(
    oil_seq[["WTISPLC", "WTI_Realized_Vol", "CBOE_OVX"]], how="inner"
)

ret_df = close_df.pct_change().fillna(0)
roll12_max = close_df.rolling(12, min_periods=1).max()
dd12_df = (close_df - roll12_max) / roll12_max
bear12_df = (dd12_df <= -0.20).astype(int)
cum_max = close_df.cummax()
dd_cum_df = (close_df - cum_max) / cum_max

feat_df = pd.DataFrame(index=master_df.index)
feat_df["TAIEX_Ret"] = close_df["Taiwan_TAIEX"].pct_change()
feat_df["WTI_Ret"] = master_df["WTISPLC"].pct_change()
feat_df["WTI_RV"] = master_df["WTI_Realized_Vol"]
feat_df["OVX"] = master_df["CBOE_OVX"]

train_X = feat_df.dropna()
scaler = StandardScaler()
scaler.fit(train_X)

model_params = {
    "scaler_mean": scaler.mean_.tolist(),
    "scaler_scale": scaler.scale_.tolist(),
    "latest_date": master_df.index[-1],
    "latest_wti": float(master_df["WTISPLC"].iloc[-1]),
    "latest_rv": float(master_df["WTI_Realized_Vol"].iloc[-1]),
    "latest_ovx": float(master_df["CBOE_OVX"].iloc[-1]),
    "countries": {},
}

for c in countries:
  y_ret = close_df[c].pct_change().shift(-1).loc[train_X.index]
  y_bear = bear12_df[c].shift(-1).loc[train_X.index]
  valid_idx = y_ret.dropna().index.intersection(y_bear.dropna().index)
  X_v = scaler.transform(train_X.loc[valid_idx])

  reg = Ridge(alpha=10.0).fit(X_v, y_ret.loc[valid_idx])
  res_std = float(np.std(y_ret.loc[valid_idx] - reg.predict(X_v)))
  clf = LogisticRegression(C=1.0).fit(X_v, y_bear.loc[valid_idx])

  model_params["countries"][c] = {
      "name": MARKET_CONFIG[c]["name"],
      "latest_close": float(close_df[c].iloc[-1]),
      "cagr": float(stats_df.loc[c, "年化報酬率 (CAGR)"]),
      "vol": float(stats_df.loc[c, "年化波動率"]),
      "mdd": float(stats_df.loc[c, "最大回撤 (MDD)"]),
      "corr_us": float(corr_df.loc[c, "US_SP500"]),
      "reg_coef": reg.coef_.tolist(),
      "reg_intercept": float(reg.intercept_),
      "res_std": res_std,
      "clf_coef": clf.coef_[0].tolist(),
      "clf_intercept": float(clf.intercept_[0]),
  }

recent_60_dates = daily_close_df.index[-60:].tolist()
live_tw_close = float(daily_close_df["Taiwan_TAIEX"].dropna().iloc[-1])
live_wti_val = float(daily_close_df["WTI_Crude"].dropna().iloc[-1])
live_ovx_val = float(daily_close_df["CBOE_OVX"].dropna().iloc[-1])

daily_live_payload = {
    "update_timestamp": f"{now_str} (排程群組: {target_group})",
    "latest_trade_date": daily_close_df.index[-1],
    "live_wti": round(live_wti_val, 2),
    "live_ovx": round(live_ovx_val, 2),
    "recent_dates": recent_60_dates,
    "markets": {},
}

base_tw_m = float(close_df["Taiwan_TAIEX"].iloc[-1])
base_wti_m = float(master_df["WTISPLC"].iloc[-1])
base_rv_m = float(master_df["WTI_Realized_Vol"].iloc[-1])

tw_ret_live = (live_tw_close - base_tw_m) / base_tw_m
wti_ret_live = (live_wti_val - base_wti_m) / base_wti_m
rv_est_live = base_rv_m * (1 + abs(wti_ret_live))
x_live_scaled = scaler.transform(
    [[tw_ret_live, wti_ret_live, rv_est_live, live_ovx_val]]
)[0]

for c in countries:
  m_info = model_params["countries"][c]
  c_open = float(daily_open_df[c].dropna().iloc[-1])
  c_close = float(daily_close_df[c].dropna().iloc[-1])
  c_prev = float(daily_close_df[c].dropna().iloc[-2])
  day_chg = ((c_close - c_prev) / c_prev) * 100

  pred_ret = m_info["reg_intercept"] + sum(
      m_info["reg_coef"][i] * x_live_scaled[i] for i in range(4)
  )
  logit_z = m_info["clf_intercept"] + sum(
      m_info["clf_coef"][i] * x_live_scaled[i] for i in range(4)
  )
  bear_prob = float(1 / (1 + np.exp(-logit_z)))
  target_pt = c_close * (1 + pred_ret)

  if bear_prob >= 0.50 or pred_ret <= -0.015:
    sig = "偏空警戒 (熊市高風險)"
    badge = "badge-danger"
  elif pred_ret >= 0.008 and bear_prob < 0.30:
    sig = "多頭延續 (偏多看待)"
    badge = "badge-success"
  else:
    sig = "區間震盪 (中性觀望)"
    badge = "badge-warn"

  daily_live_payload["markets"][c] = {
      "name": MARKET_CONFIG[c]["name"],
      "close_cst": MARKET_CONFIG[c]["close_cst"],
      "sync_time": sync_timestamps.get(c, now_str),
      "open": round(c_open, 2),
      "close": round(c_close, 2),
      "day_chg_pct": round(day_chg, 2),
      "pred_ret_pct": round(pred_ret * 100, 2),
      "target_pt": round(target_pt, 2),
      "bear_prob_pct": round(bear_prob * 100, 1),
      "signal": sig,
      "badge": badge,
      "recent_open": daily_open_df[c].iloc[-60:].round(2).tolist(),
      "recent_close": daily_close_df[c].iloc[-60:].round(2).tolist(),
  }

history_data = {
    "dates": master_df.index.tolist(),
    "wti": master_df["WTISPLC"].round(2).fillna(0).tolist(),
    "wti_rv": master_df["WTI_Realized_Vol"].round(2).fillna(0).tolist(),
    "ovx": master_df["CBOE_OVX"].round(2).fillna(-1).tolist(),
    "close": {c: close_df[c].round(2).tolist() for c in countries},
    "ret": {c: (ret_df[c] * 100).round(2).tolist() for c in countries},
    "dd12": {c: (dd12_df[c] * 100).round(2).tolist() for c in countries},
    "dd_cum": {c: (dd_cum_df[c] * 100).round(2).tolist() for c in countries},
}

json_models = json.dumps(model_params, ensure_ascii=False)
json_history = json.dumps(history_data, ensure_ascii=False)
json_daily = json.dumps(daily_live_payload, ensure_ascii=False)

html_content = f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>台股與 G7 跨國量化預測與分時段自動更新儀表板</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<style>
  :root {{
    --primary: #1b365d; --secondary: #2b547e; --accent: #0ea5e9;
    --bg: #f1f5f9; --card: #ffffff; --text: #1e293b; --muted: #64748b;
    --danger: #dc2626; --success: #16a34a; --warning: #d97706; --border: #e2e8f0;
  }}
  * {{ box-sizing: border-box; font-family: "Microsoft JhengHei", "Segoe UI", sans-serif; }}
  body {{ margin: 0; background: var(--bg); color: var(--text); }}
  header {{
    background: linear-gradient(135deg, var(--primary), #0f172a);
    color: white; padding: 20px 32px; display: flex; justify-content: space-between; align-items: center;
    box-shadow: 0 4px 12px rgba(0,0,0,0.12);
  }}
  header h1 {{ margin: 0; font-size: 20px; }}
  header .sub {{ font-size: 12.5px; color: #93c5fd; margin-top: 4px; }}
  .container {{ max-width: 1400px; margin: 22px auto; padding: 0 20px; }}
  .control-panel {{
    background: var(--card); border-radius: 12px; padding: 20px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.05); border: 1px solid var(--border); margin-bottom: 20px;
  }}
  .top-tabs {{
    display: flex; flex-wrap: wrap; gap: 12px; justify-content: space-between;
    border-bottom: 2px solid var(--border); padding-bottom: 14px; margin-bottom: 16px;
  }}
  .tab-group {{ display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }}
  .tab-label {{ font-size: 13px; font-weight: bold; color: var(--muted); }}
  .btn-tab {{
    padding: 8px 15px; border-radius: 8px; border: 1px solid var(--border);
    background: #f8fafc; color: var(--text); font-weight: 600; cursor: pointer; font-size: 13.5px;
  }}
  .btn-tab.active {{ background: var(--primary); color: white; border-color: var(--primary); }}
  .btn-tab.active-live {{ background: #b91c1c; color: white; border-color: #b91c1c; }}
  .btn-tab.active-green {{ background: #0f766e; color: white; border-color: #0f766e; }}
  .inputs-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; align-items: end; }}
  .field {{ display: flex; flex-direction: column; gap: 5px; }}
  .field label {{ font-size: 12.5px; font-weight: bold; color: var(--secondary); }}
  .field input, .field select {{ padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 14px; background: #fff; }}
  .btn-run {{ padding: 10px 18px; border-radius: 8px; border: none; background: var(--accent); color: white; font-weight: bold; cursor: pointer; }}
  .btn-stress {{ padding: 10px 14px; border-radius: 8px; border: 1px solid #fca5a5; background: #fef2f2; color: var(--danger); font-weight: bold; cursor: pointer; }}
  .live-banner {{
    background: #fef2f2; border: 1px solid #fecaca; border-left: 5px solid #dc2626;
    border-radius: 8px; padding: 14px 18px; font-size: 13.5px; color: #7f1d1d;
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;
  }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 20px; }}
  .kpi-card {{ background: var(--card); border-radius: 12px; padding: 16px 20px; border: 1px solid var(--border); }}
  .kpi-title {{ font-size: 12.5px; color: var(--muted); font-weight: bold; }}
  .kpi-val {{ font-size: 24px; font-weight: 800; margin: 6px 0 4px; color: var(--primary); }}
  .kpi-sub {{ font-size: 12px; color: var(--muted); }}
  .card {{ background: var(--card); border-radius: 12px; padding: 20px; border: 1px solid var(--border); margin-bottom: 20px; }}
  .card h2 {{ margin: 0 0 14px; font-size: 16.5px; color: var(--primary); border-left: 4px solid var(--accent); padding-left: 10px; }}
  .analysis-box {{ background: #f8fafc; border-left: 4px solid var(--primary); padding: 14px 18px; border-radius: 0 8px 8px 0; line-height: 1.7; font-size: 14px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{ background: var(--primary); color: white; padding: 10px 10px; text-align: right; }}
  th:first-child, td:first-child {{ text-align: left; }}
  td {{ padding: 10px 10px; border-bottom: 1px solid var(--border); text-align: right; }}
  tr.highlight-tw {{ background: #eff6ff; font-weight: bold; }}
  .badge {{ padding: 4px 9px; border-radius: 999px; font-size: 11.5px; font-weight: bold; display: inline-block; }}
  .badge-danger {{ background: #fee2e2; color: #b91c1c; }}
  .badge-success {{ background: #dcfce7; color: #15803d; }}
  .badge-warn {{ background: #fef3c7; color: #b45309; }}
  .charts-two {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }}
  @media (max-width: 960px) {{ .charts-two {{ grid-template-columns: 1fr; }} }}
  .hidden {{ display: none !important; }}
</style>
</head>
<body>

<header>
  <div>
    <h1>台股與 G7 跨國股市量化預測與分時段自動更新儀表板</h1>
    <div class="sub">支援依亞洲、歐洲、美洲不同開收盤時段自動抓取並局部更新 Excel 與推測模型</div>
  </div>
  <div style="text-align:right; font-size:12.5px; color:#cbd5e1;">
    最後排程執行：<strong style="color:#fff;" id="hdrUpdateTime"></strong><br>
    資料庫最新日期：<strong style="color:#38bdf8;" id="hdrTradeDate"></strong>
  </div>
</header>

<div class="container">
  <div class="control-panel">
    <div class="top-tabs">
      <div class="tab-group">
        <span class="tab-label">1. 顯示與更新模式：</span>
        <button class="btn-tab" id="btnScopeSingle" onclick="setScope('SINGLE')">模式一：特別指定單一國家</button>
        <button class="btn-tab" id="btnScopeAll" onclick="setScope('ALL')">模式二：顯示所有國家 (台股 + G7)</button>
        <button class="btn-tab active-live" id="btnScopeDaily" onclick="setScope('DAILY')">模式三：每日分時段即時更新</button>
      </div>
      <div class="tab-group" id="subFuncGroup">
        <span class="tab-label">2. 分析功能：</span>
        <button class="btn-tab active-green" id="btnFuncPredict" onclick="setFunc('PREDICT')">自訂情境輸入預測</button>
        <button class="btn-tab" id="btnFuncHistory" onclick="setFunc('HISTORY')">特定年月歷史分析</button>
      </div>
    </div>

    <div id="dailyLiveRow" class="live-banner">
      <div>
        <strong>🟢 分時段盤後自動排程運作中：</strong>系統依據各國收盤時間（台股 13:45、日股 14:45、歐股 01:15、美加原油 05:20）自動抓取並更新 <code>台股與G7每日開盤收盤資料庫.xlsx</code>。
      </div>
      <div style="display:flex; gap:8px; align-items:center;">
        <label style="font-weight:bold;">檢視日線走勢市場：</label>
        <select id="dailySelectCountry" onchange="refreshDashboard()" style="padding:6px 10px; border-radius:6px; border:1px solid #fca5a5;"></select>
      </div>
    </div>

    <div class="inputs-grid hidden" style="margin-bottom: 14px;" id="singleCountryRow">
      <div class="field"><label>選擇指定分析國家 / 指數</label><select id="selectCountry" onchange="refreshDashboard()"></select></div>
    </div>

    <div class="inputs-grid hidden" id="predictInputsRow">
      <div class="field"><label>當月台股收盤指數 (TAIEX)</label><input type="number" id="inTaiex" step="10"></div>
      <div class="field"><label>當月 WTI 原油價格 (美元/桶)</label><input type="number" id="inWti" step="0.5"></div>
      <div class="field"><label>當月 CBOE OVX 波動率指數</label><input type="number" id="inOvx" step="0.5"></div>
      <div style="display:flex; gap:8px;">
        <button class="btn-run" onclick="refreshDashboard()">執行即時預測</button>
        <button class="btn-stress" onclick="applyStressTest()">油價恐慌壓力測試</button>
        <button class="btn-tab" onclick="resetPredictDefaults()">重設基準值</button>
      </div>
    </div>

    <div class="inputs-grid hidden" id="historyInputsRow">
      <div class="field"><label>選擇歷史年份</label><select id="selYear" onchange="syncMonthOptions()"></select></div>
      <div class="field"><label>選擇歷史月份</label><select id="selMonth" onchange="refreshDashboard()"></select></div>
      <div style="display:flex; gap:8px;">
        <button class="btn-run" onclick="refreshDashboard()">調閱該月數據與分析</button>
        <button class="btn-tab" onclick="jumpDate('2008','10')">2008金融海嘯</button>
        <button class="btn-tab" onclick="jumpDate('2020','03')">2020疫情衝擊</button>
      </div>
    </div>
  </div>

  <div class="kpi-grid" id="kpiContainer"></div>

  <div class="card">
    <h2 id="analysisTitle">每日收盤自動推估與量化研判</h2>
    <div class="analysis-box" id="analysisText"></div>
  </div>

  <div class="card" id="allCountriesTableCard">
    <h2 id="tableTitle">台股與 G7 八大市場分時段開收盤與自動推測總表</h2>
    <div style="overflow-x:auto;">
      <table id="mainTable">
        <thead id="tableHead"></thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>
  </div>

  <div class="charts-two">
    <div class="card"><h2 id="chart1Title">近 60 個交易日開盤與收盤價走勢</h2><canvas id="chart1" height="170"></canvas></div>
    <div class="card"><h2 id="chart2Title">各國最新自動推測熊市風險機率 (%)</h2><canvas id="chart2" height="170"></canvas></div>
  </div>
</div>

<script>
const MODELS = {json_models};
const HISTORY = {json_history};
const DAILY = {json_daily};
const COUNTRY_KEYS = Object.keys(MODELS.countries);

let currentScope = 'DAILY';
let currentFunc = 'PREDICT';
let chart1Instance = null;
let chart2Instance = null;

function init() {{
  document.getElementById('hdrUpdateTime').innerText = DAILY.update_timestamp;
  document.getElementById('hdrTradeDate').innerText = DAILY.latest_trade_date;

  const selC = document.getElementById('selectCountry');
  const selDailyC = document.getElementById('dailySelectCountry');
  COUNTRY_KEYS.forEach(k => {{
    const opt1 = document.createElement('option'); opt1.value = k; opt1.innerText = MODELS.countries[k].name; selC.appendChild(opt1);
    const opt2 = document.createElement('option'); opt2.value = k; opt2.innerText = MODELS.countries[k].name; selDailyC.appendChild(opt2);
  }});

  const years = [...new Set(HISTORY.dates.map(d => d.slice(0, 4)))];
  const selY = document.getElementById('selYear');
  years.forEach(y => {{ const opt = document.createElement('option'); opt.value = y; opt.innerText = y + ' 年'; selY.appendChild(opt); }});
  selY.value = MODELS.latest_date.slice(0, 4);
  syncMonthOptions(MODELS.latest_date.slice(5, 7));

  document.getElementById('inTaiex').value = DAILY.markets['Taiwan_TAIEX'].close.toFixed(2);
  document.getElementById('inWti').value = DAILY.live_wti.toFixed(2);
  document.getElementById('inOvx').value = DAILY.live_ovx.toFixed(2);
  setScope('DAILY');
}}

function syncMonthOptions(defaultMonth = null) {{
  const y = document.getElementById('selYear').value;
  const selM = document.getElementById('selMonth');
  const prevM = defaultMonth || selM.value;
  selM.innerHTML = '';
  const months = HISTORY.dates.filter(d => d.startsWith(y)).map(d => d.slice(5, 7));
  months.forEach(m => {{ const opt = document.createElement('option'); opt.value = m; opt.innerText = m + ' 月'; selM.appendChild(opt); }});
  if (months.includes(prevM)) selM.value = prevM;
  if (currentScope !== 'DAILY') refreshDashboard();
}}

function jumpDate(y, m) {{ document.getElementById('selYear').value = y; syncMonthOptions(m); }}
function resetPredictDefaults() {{
  document.getElementById('inTaiex').value = DAILY.markets['Taiwan_TAIEX'].close.toFixed(2);
  document.getElementById('inWti').value = DAILY.live_wti.toFixed(2);
  document.getElementById('inOvx').value = DAILY.live_ovx.toFixed(2);
  refreshDashboard();
}}
function applyStressTest() {{
  document.getElementById('inTaiex').value = (DAILY.markets['Taiwan_TAIEX'].close * 0.94).toFixed(2);
  document.getElementById('inWti').value = (DAILY.live_wti * 1.18).toFixed(2);
  document.getElementById('inOvx').value = "68.00";
  refreshDashboard();
}}

function setScope(scope) {{
  currentScope = scope;
  document.getElementById('btnScopeSingle').classList.toggle('active', scope === 'SINGLE');
  document.getElementById('btnScopeAll').classList.toggle('active', scope === 'ALL');
  document.getElementById('btnScopeDaily').classList.toggle('active-live', scope === 'DAILY');

  const isDaily = (scope === 'DAILY');
  document.getElementById('dailyLiveRow').classList.toggle('hidden', !isDaily);
  document.getElementById('subFuncGroup').classList.toggle('hidden', isDaily);
  document.getElementById('singleCountryRow').classList.toggle('hidden', scope !== 'SINGLE');

  if (isDaily) {{
    document.getElementById('predictInputsRow').classList.add('hidden');
    document.getElementById('historyInputsRow').classList.add('hidden');
  }} else {{
    setFunc(currentFunc);
  }}
  refreshDashboard();
}}

function setFunc(func) {{
  currentFunc = func;
  document.getElementById('btnFuncPredict').classList.toggle('active-green', func === 'PREDICT');
  document.getElementById('btnFuncHistory').classList.toggle('active-green', func === 'HISTORY');
  if (currentScope !== 'DAILY') {{
    document.getElementById('predictInputsRow').classList.toggle('hidden', func !== 'PREDICT');
    document.getElementById('historyInputsRow').classList.toggle('hidden', func !== 'HISTORY');
  }}
  refreshDashboard();
}}

function refreshDashboard() {{
  if (currentScope === 'DAILY') renderDailyLiveView();
  else if (currentFunc === 'PREDICT') renderPredictView();
  else renderHistoryView();
}}

function renderDailyLiveView() {{
  const tw = DAILY.markets['Taiwan_TAIEX'];
  const us = DAILY.markets['US_SP500'];
  const avgBear = COUNTRY_KEYS.reduce((s, k) => s + DAILY.markets[k].bear_prob_pct, 0) / COUNTRY_KEYS.length;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">台股最新收盤 (收盤13:30)</div><div class="kpi-val">${{tw.close.toLocaleString()}}</div><div class="kpi-sub">開盤：${{tw.open.toLocaleString()}} | 單日：${{(tw.day_chg_pct>=0?'+':'') + tw.day_chg_pct.toFixed(2)}}%</div></div>
    <div class="kpi-card"><div class="kpi-title">台股自動推測目標點位</div><div class="kpi-val">${{tw.target_pt.toLocaleString()}}</div><div class="kpi-sub">推估報酬：${{(tw.pred_ret_pct>=0?'+':'') + tw.pred_ret_pct.toFixed(2)}}%</div></div>
    <div class="kpi-card"><div class="kpi-title">原油 / OVX (美盤05:00收)</div><div class="kpi-val">$${{DAILY.live_wti.toFixed(2)}}</div><div class="kpi-sub">CBOE OVX 恐慌指數：${{DAILY.live_ovx.toFixed(2)}}</div></div>
    <div class="kpi-card"><div class="kpi-title">八大市場平均熊市機率</div><div class="kpi-val" style="color:${{avgBear>=50?'var(--danger)':'var(--primary)'}}">${{avgBear.toFixed(1)}}%</div><div class="kpi-sub">台股熊市機率：${{tw.bear_prob_pct.toFixed(1)}}%</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式三：分時段盤後自動推估】最近排程：${{DAILY.update_timestamp}}`;
  document.getElementById('analysisText').innerHTML = `
    <strong>【分時段抓取運作機制】</strong>本系統依據各地交易所實際收盤時間分批自動更新（<strong>台股 13:45、日股 14:45、歐股四國 01:15、美加與原油 05:20</strong>），確保各國數據皆為真實收盤後的第一手數值，不會抓到未開盤或盤中跳動價格。<br>
    <strong>【最新推論摘要】</strong>台股最新收盤 <b>${{tw.close.toLocaleString()}}</b> 點，模型自動推測後續目標點位為 <b>${{tw.target_pt.toLocaleString()}}</b> 點（預期報酬 <b>${{(tw.pred_ret_pct>=0?'+':'') + tw.pred_ret_pct.toFixed(2)}}%</b>），熊市風險機率 <b>${{tw.bear_prob_pct.toFixed(1)}}%</b>（<b>${{tw.signal}}</b>）。
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "台股與 G7 八大市場分時段開收盤與自動推測總表";
  document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>台灣收盤時點</th><th>當日開盤價</th><th>當日收盤價</th><th>單日漲跌</th><th>推測目標點位</th><th>熊市機率</th><th>各國獨立更新時間紀錄</th></tr>`;
  document.getElementById('tableBody').innerHTML = COUNTRY_KEYS.map(k => {{
    const m = DAILY.markets[k];
    return `<tr class="${{k==='Taiwan_TAIEX'?'highlight-tw':''}}">
      <td>${{m.name}}</td>
      <td>${{m.close_cst}}</td>
      <td>${{m.open.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td>
      <td><strong>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td style="color:${{m.day_chg_pct>=0?'var(--success)':'var(--danger)'}}; font-weight:bold;">${{(m.day_chg_pct>=0?'+':'') + m.day_chg_pct.toFixed(2)}}%</td>
      <td>${{m.target_pt.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td>
      <td><strong>${{m.bear_prob_pct.toFixed(1)}}%</strong></td>
      <td style="font-size:11.5px; color:var(--muted);">${{m.sync_time}}</td>
    </tr>`;
  }}).join('');

  const selDailyK = document.getElementById('dailySelectCountry').value || 'Taiwan_TAIEX';
  const selDailyM = DAILY.markets[selDailyK];
  document.getElementById('chart1Title').innerText = `${{selDailyM.name}} 近 60 個交易日開盤價 vs 收盤價走勢`;
  document.getElementById('chart2Title').innerText = "各國最新自動推測熊市風險機率 (%)";

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();

  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{
      labels: DAILY.recent_dates,
      datasets: [
        {{ label: '每日收盤價 (Close)', data: selDailyM.recent_close, borderColor: '#1b365d', backgroundColor: 'rgba(27,54,93,0.1)', borderWidth: 2, fill: true, tension: 0.2 }},
        {{ label: '每日開盤價 (Open)', data: selDailyM.recent_open, borderColor: '#f59e0b', borderDash: [4, 4], borderWidth: 1.6, fill: false, tension: 0.2 }}
      ]
    }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{
      labels: COUNTRY_KEYS.map(k => DAILY.markets[k].name.split(' ')[0]),
      datasets: [{{
        label: '熊市預警機率 (%)',
        data: COUNTRY_KEYS.map(k => DAILY.markets[k].bear_prob_pct),
        backgroundColor: COUNTRY_KEYS.map(k => DAILY.markets[k].bear_prob_pct >= 50 ? '#dc2626' : '#0ea5e9')
      }}]
    }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
}}

function computePredictions() {{
  const inTaiex = parseFloat(document.getElementById('inTaiex').value) || DAILY.markets['Taiwan_TAIEX'].close;
  const inWti = parseFloat(document.getElementById('inWti').value) || DAILY.live_wti;
  const inOvx = parseFloat(document.getElementById('inOvx').value) || DAILY.live_ovx;

  const baseTw = MODELS.countries['Taiwan_TAIEX'].latest_close;
  const taiexRet = (inTaiex - baseTw) / baseTw;
  const wtiRet = (inWti - MODELS.latest_wti) / MODELS.latest_wti;
  const rvEst = MODELS.latest_rv * (1 + Math.abs(wtiRet));

  const rawX = [taiexRet, wtiRet, rvEst, inOvx];
  const scaledX = rawX.map((v, i) => (v - MODELS.scaler_mean[i]) / MODELS.scaler_scale[i]);

  const results = {{}};
  COUNTRY_KEYS.forEach(c => {{
    const m = MODELS.countries[c];
    const baseIdx = (c === 'Taiwan_TAIEX') ? inTaiex : DAILY.markets[c].close;
    let predRet = m.reg_intercept;
    let logitZ = m.clf_intercept;
    for (let i = 0; i < 4; i++) {{
      predRet += m.reg_coef[i] * scaledX[i];
      logitZ += m.clf_coef[i] * scaledX[i];
    }}
    const bearProb = 1 / (1 + Math.exp(-logitZ));
    const targetIdx = baseIdx * (1 + predRet);
    const lowBand = baseIdx * (1 + predRet - m.res_std);
    const highBand = baseIdx * (1 + predRet + m.res_std);

    let signal = "區間震盪 (中性觀望)"; let badgeClass = "badge-warn";
    if (bearProb >= 0.50 || predRet <= -0.015) {{ signal = "偏空警戒 (熊市高風險)"; badgeClass = "badge-danger"; }}
    else if (predRet >= 0.008 && bearProb < 0.30) {{ signal = "多頭延續 (偏多看待)"; badgeClass = "badge-success"; }}

    results[c] = {{ key: c, name: m.name, baseIdx, predRet, targetIdx, lowBand, highBand, bearProb, signal, badgeClass, cagr: m.cagr, vol: m.vol, mdd: m.mdd, corr_us: m.corr_us }};
  }});
  return {{ inTaiex, inWti, inOvx, results }};
}}

function renderPredictView() {{
  const data = computePredictions();
  const kpiDiv = document.getElementById('kpiContainer');
  if (currentScope === 'ALL') {{
    const tw = data.results['Taiwan_TAIEX']; const us = data.results['US_SP500'];
    const avgProb = COUNTRY_KEYS.reduce((acc, k) => acc + data.results[k].bearProb, 0) / COUNTRY_KEYS.length;
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">台股預測目標點位</div><div class="kpi-val">${{tw.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:0}})}}</div><div class="kpi-sub">預期報酬：${{(tw.predRet*100 >= 0 ? '+' : '') + (tw.predRet*100).toFixed(2)}}%</div></div>
      <div class="kpi-card"><div class="kpi-title">台股熊市預警機率</div><div class="kpi-val">${{(tw.bearProb*100).toFixed(1)}}%</div><div class="kpi-sub">${{tw.signal}}</div></div>
      <div class="kpi-card"><div class="kpi-title">美股標普500 熊市機率</div><div class="kpi-val">${{(us.bearProb*100).toFixed(1)}}%</div><div class="kpi-sub">目標點位：${{us.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:0}})}}</div></div>
      <div class="kpi-card"><div class="kpi-title">八大市場平均熊市風險</div><div class="kpi-val">${{(avgProb*100).toFixed(1)}}%</div><div class="kpi-sub">自訂情境模擬</div></div>
    `;
    document.getElementById('analysisTitle').innerText = "模式二：全市場自訂情境量化預測研判（台股 + G7）";
    document.getElementById('analysisText').innerHTML = `自訂輸入台股 <b>${{data.inTaiex.toLocaleString()}}</b> 點、WTI 原油 <b>$${{data.inWti.toFixed(2)}}</b>、OVX <b>${{data.inOvx.toFixed(2)}}</b>，八大市場平均熊市機率為 <b>${{(avgProb*100).toFixed(1)}}%</b>。`;
    document.getElementById('allCountriesTableCard').classList.remove('hidden');
    document.getElementById('tableTitle').innerText = "台股與 G7 八大市場自訂情境預測總表";
    document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>基準點位</th><th>預測下期報酬</th><th>預測目標點位</th><th>1倍標準差區間</th><th>熊市機率</th><th>多空走向研判</th></tr>`;
    document.getElementById('tableBody').innerHTML = COUNTRY_KEYS.map(k => {{
      const r = data.results[k];
      return `<tr class="${{k==='Taiwan_TAIEX'?'highlight-tw':''}}"><td>${{r.name}}</td><td>${{r.baseIdx.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td><td>${{(r.predRet*100>=0?'+':'') + (r.predRet*100).toFixed(2)}}%</td><td>${{r.targetIdx.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td><td>${{r.lowBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}} ~ ${{r.highBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}}</td><td><strong>${{(r.bearProb*100).toFixed(1)}}%</strong></td><td><span class="badge ${{r.badgeClass}}">${{r.signal}}</span></td></tr>`;
    }}).join('');
    renderSimpleCharts(COUNTRY_KEYS.map(k => data.results[k].name.split(' ')[0]), COUNTRY_KEYS.map(k => +(data.results[k].bearProb * 100).toFixed(1)), COUNTRY_KEYS.map(k => +(data.results[k].predRet * 100).toFixed(2)), "跨國熊市預警機率 (%)", "跨國預期報酬率 (%)", "bar");
  }} else {{
    const selK = document.getElementById('selectCountry').value; const r = data.results[selK];
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">${{r.name}} 基準點位</div><div class="kpi-val">${{r.baseIdx.toLocaleString(undefined, {{maximumFractionDigits:2}})}}</div><div class="kpi-sub">年化報酬：${{(r.cagr*100).toFixed(2)}}%</div></div>
      <div class="kpi-card"><div class="kpi-title">預測目標點位</div><div class="kpi-val">${{r.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:2}})}}</div><div class="kpi-sub">預期報酬：${{(r.predRet*100>=0?'+':'') + (r.predRet*100).toFixed(2)}}%</div></div>
      <div class="kpi-card"><div class="kpi-title">技術性熊市機率</div><div class="kpi-val">${{(r.bearProb*100).toFixed(1)}}%</div><div class="kpi-sub"><span class="badge ${{r.badgeClass}}">${{r.signal}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">波動區間</div><div class="kpi-val" style="font-size:19px;">${{r.lowBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}} ~ ${{r.highBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}}</div><div class="kpi-sub">最大回撤：${{(r.mdd*100).toFixed(2)}}%</div></div>
    `;
    document.getElementById('analysisTitle').innerText = `模式一：【單一市場深度預測】${{r.name}}`;
    document.getElementById('analysisText').innerHTML = `針對 <b>${{r.name}}</b>，模型預估報酬率 <b>${{(r.predRet*100>=0?'+':'') + (r.predRet*100).toFixed(2)}}%</b>，目標點位 <b>${{r.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:2}})}}</b> 點，熊市機率 <b>${{(r.bearProb*100).toFixed(1)}}%</b>。`;
    document.getElementById('allCountriesTableCard').classList.add('hidden');
    renderSimpleCharts(HISTORY.dates.slice(-36), HISTORY.close[selK].slice(-36), HISTORY.dd12[selK].slice(-36), `${{r.name}} 近三年收盤走勢`, `${{r.name}} 近三年 12M 回撤 (%)`, "line");
  }}
}}

function renderHistoryView() {{
  const y = document.getElementById('selYear').value; const m = document.getElementById('selMonth').value;
  const targetDate = `${{y}}-${{m}}`; const idx = HISTORY.dates.indexOf(targetDate);
  if (idx === -1) return;
  const wtiVal = HISTORY.wti[idx]; const rvVal = HISTORY.wti_rv[idx]; const ovxVal = HISTORY.ovx[idx] >= 0 ? HISTORY.ovx[idx].toFixed(2) : "尚未發布";
  const kpiDiv = document.getElementById('kpiContainer');
  if (currentScope === 'ALL') {{
    const twClose = HISTORY.close['Taiwan_TAIEX'][idx]; const twRet = HISTORY.ret['Taiwan_TAIEX'][idx];
    const bearCount = COUNTRY_KEYS.filter(k => HISTORY.dd12[k][idx] <= -20).length;
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">查詢時間點</div><div class="kpi-val">${{targetDate}}</div><div class="kpi-sub">WTI 油價：$${{wtiVal.toFixed(2)}}</div></div>
      <div class="kpi-card"><div class="kpi-title">台股收盤</div><div class="kpi-val">${{twClose.toLocaleString()}}</div><div class="kpi-sub">單月：${{(twRet>=0?'+':'') + twRet.toFixed(2)}}%</div></div>
      <div class="kpi-card"><div class="kpi-title">原油波動率 / OVX</div><div class="kpi-val">${{rvVal.toFixed(1)}}%</div><div class="kpi-sub">OVX：${{ovxVal}}</div></div>
      <div class="kpi-card"><div class="kpi-title">熊市國家數</div><div class="kpi-val">${{bearCount}} / 8 國</div><div class="kpi-sub">12M回撤 ≤ -20%</div></div>
    `;
    document.getElementById('analysisTitle').innerText = `【歷史回溯】${{targetDate}} 全球股市狀態`;
    document.getElementById('analysisText').innerHTML = `在 <b>${{targetDate}}</b> 月底，WTI 原油為 <b>$${{wtiVal.toFixed(2)}}</b> 美元（OVX：<b>${{ovxVal}}</b>），全球共有 <b>${{bearCount}}</b> 個市場陷入週期性技術熊市。`;
    document.getElementById('allCountriesTableCard').classList.remove('hidden');
    document.getElementById('tableTitle').innerText = `${{targetDate}} 台股與 G7 歷史實證總表`;
    document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>收盤指數</th><th>單月報酬</th><th>12M回撤</th><th>歷史高點回撤</th><th>狀態判定</th></tr>`;
    document.getElementById('tableBody').innerHTML = COUNTRY_KEYS.map(k => {{
      const cVal = HISTORY.close[k][idx]; const rVal = HISTORY.ret[k][idx]; const dd12 = HISTORY.dd12[k][idx]; const ddCum = HISTORY.dd_cum[k][idx]; const isBear = dd12 <= -20;
      return `<tr class="${{k==='Taiwan_TAIEX'?'highlight-tw':''}}"><td>${{MODELS.countries[k].name}}</td><td>${{cVal.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td><td>${{(rVal>=0?'+':'') + rVal.toFixed(2)}}%</td><td>${{dd12.toFixed(2)}}%</td><td>${{ddCum.toFixed(2)}}%</td><td><span class="badge ${{isBear?'badge-danger':'badge-success'}}">${{isBear?'技術性熊市':'非熊市區間'}}</span></td></tr>`;
    }}).join('');
    renderSimpleCharts(COUNTRY_KEYS.map(k => MODELS.countries[k].name.split(' ')[0]), COUNTRY_KEYS.map(k => HISTORY.dd12[k][idx]), COUNTRY_KEYS.map(k => HISTORY.ret[k][idx]), `${{targetDate}} 12M 回撤 (%)`, `${{targetDate}} 單月報酬 (%)`, "bar");
  }} else {{
    const selK = document.getElementById('selectCountry').value; const mName = MODELS.countries[selK].name;
    const cVal = HISTORY.close[selK][idx]; const rVal = HISTORY.ret[selK][idx]; const dd12 = HISTORY.dd12[selK][idx]; const ddCum = HISTORY.dd_cum[selK][idx];
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">${{mName}} (${{targetDate}})</div><div class="kpi-val">${{cVal.toLocaleString()}}</div><div class="kpi-sub">單月：${{(rVal>=0?'+':'') + rVal.toFixed(2)}}%</div></div>
      <div class="kpi-card"><div class="kpi-title">12M 回撤</div><div class="kpi-val">${{dd12.toFixed(2)}}%</div><div class="kpi-sub">${{dd12<=-20?'週期性熊市':'正常區間'}}</div></div>
      <div class="kpi-card"><div class="kpi-title">歷史高點回撤</div><div class="kpi-val">${{ddCum.toFixed(2)}}%</div><div class="kpi-sub">相較 1999 高點</div></div>
      <div class="kpi-card"><div class="kpi-title">同期油價</div><div class="kpi-val">$${{wtiVal.toFixed(2)}}</div><div class="kpi-sub">OVX：${{ovxVal}}</div></div>
    `;
    document.getElementById('analysisTitle').innerText = `【單一市場歷史回溯】${{mName}} (${{targetDate}})`;
    document.getElementById('analysisText').innerHTML = `<b>${{mName}}</b> 於 <b>${{targetDate}}</b> 收盤 <b>${{cVal.toLocaleString()}}</b>，單月報酬 <b>${{(rVal>=0?'+':'') + rVal.toFixed(2)}}%</b>。`;
    document.getElementById('allCountriesTableCard').classList.add('hidden');
    const sI = Math.max(0, idx - 12); const eI = Math.min(HISTORY.dates.length, idx + 13);
    renderSimpleCharts(HISTORY.dates.slice(sI, eI), HISTORY.close[selK].slice(sI, eI), HISTORY.dd12[selK].slice(sI, eI), `${{mName}} 前後一年走勢`, `${{mName}} 前後一年回撤 (%)`, "line");
  }}
}}

function renderSimpleCharts(labels, data1, data2, title1, title2, type) {{
  document.getElementById('chart1Title').innerText = title1;
  document.getElementById('chart2Title').innerText = title2;
  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: type,
    data: {{ labels: labels, datasets: [{{ label: title1, data: data1, backgroundColor: type === 'bar' ? '#1b365d' : 'rgba(27,54,93,0.12)', borderColor: '#1b365d', borderWidth: 2, fill: type === 'line', tension: 0.25 }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: type,
    data: {{ labels: labels, datasets: [{{ label: title2, data: data2, backgroundColor: type === 'bar' ? data2.map(v => v >= 0 ? '#16a34a' : '#dc2626') : 'rgba(14,165,233,0.15)', borderColor: '#0ea5e9', borderWidth: 2, fill: type === 'line', tension: 0.25 }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
}}

init();
</script>
</body>
</html>
"""

with open(output_html, "w", encoding="utf-8") as f:
  f.write(html_content)

print(f"[{datetime.now().strftime('%H:%M:%S')}] 分時段更新完成！網頁與 Excel 皆已同步。")