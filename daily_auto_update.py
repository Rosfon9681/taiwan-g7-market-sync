import json
import os
import re
import sys
import urllib.request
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

SECTOR_LABELS = [
    "科技／AI／半導體",
    "金融／保險／高息",
    "能源／原物料／工業",
    "消費／醫藥／內需",
    "公用事業／防禦",
]

# 定義各市場代碼與所屬時區群組、總經、估值、產業佔比與主導產業邏輯
MARKET_CONFIG = {
    "Taiwan_TAIEX": {
        "sym": "^TWII",
        "name": "台灣加權 (TAIEX)",
        "group": "TW",
        "close_cst": "13:30",
        "wb": "TWN",
        "bm_iso": "TWN",
        "buffett_base_pt": 23000.0,
        "buffett_base_pct": 295.0,
        "favored_bull": "AI 伺服器、先進製程半導體與高階載板／散熱供應鏈",
        "favored_bear": "高股息電信、防禦型食品與公用事業",
        "reason_bull": (
            "全球雲端資本支出與 AI 算力建置延續，台系晶圓代工與伺服器供應鏈訂單能見度高，"
            "加上實質 GDP 成長動能強勁，資金集中於高成長科技權值股。"
        ),
        "reason_bear": (
            "當大盤震盪走弱或原油與波動率升溫時，市場避險情緒升高，資金易轉向現金流穩定、"
            "波動度較低的防禦型與高股息族群。"
        ),
        "sector_weights_bull": [42, 22, 16, 12, 8],
        "sector_weights_bear": [15, 14, 18, 28, 25],
        "sector_share": [54, 18, 14, 9, 5],
        "core_sectors": ["科技／AI／半導體", "金融／保險／高息"],
        "outlook": (
            "受惠於全球 AI 伺服器、先進製程與高效能運算供應鏈需求，台股在硬體製造與"
            "半導體上下游具備高市占與技術門檻；後續需持續追蹤美國科技資本支出節奏、匯率波動與單日量能。"
        ),
        "strengths": "晶圓代工與 AI 伺服器硬體供應鏈完整、技術與良率領先。",
        "weaknesses": "單一電子權值比重高，對全球科技循環與外資進出敏感度較大。",
    },
    "US_SP500": {
        "sym": "^GSPC",
        "name": "美國標普500 (S&P 500)",
        "group": "US",
        "close_cst": "05:00",
        "wb": "USA",
        "bm_iso": "USA",
        "buffett_base_pt": 5800.0,
        "buffett_base_pct": 198.0,
        "favored_bull": "大型科技巨頭、AI 軟體與雲端基礎設施、金融與工業",
        "favored_bear": "必需性消費、醫療保健與公用事業",
        "reason_bull": (
            "企業獲利韌性與 AI 商業化變現帶動大型成長股領漲，金融與工業類股亦受惠於"
            "穩健的內需與資本支出循環。"
        ),
        "reason_bear": (
            "利率與波動率壓力升高時，高估值成長股面臨折現率修正，資金通常回流醫療保健、"
            "必需消費與公用事業等防禦板塊。"
        ),
        "sector_weights_bull": [38, 20, 18, 14, 10],
        "sector_weights_bear": [16, 15, 14, 29, 26],
        "sector_share": [34, 17, 16, 23, 10],
        "core_sectors": [
            "科技／AI／半導體",
            "金融／保險／高息",
            "消費／醫藥／內需",
        ],
        "outlook": (
            "美股具備全球最具深度與創新力的科技巨頭、雲端平台與醫療金融龍頭，產業分散度佳；"
            "前瞻焦點在於企業盈餘成長廣度、利率路徑與高估值類股的震盪消化。"
        ),
        "strengths": "科技巨頭定價權與獲利能力強、產業涵蓋完整且流動性最佳。",
        "weaknesses": "整體估值水準相對偏高，對利率預期與大型權值股財報波動敏感。",
    },
    "Japan_Nikkei225": {
        "sym": "^N225",
        "name": "日本日經225 (Nikkei)",
        "group": "JP",
        "close_cst": "14:30",
        "wb": "JPN",
        "bm_iso": "JPN",
        "buffett_base_pt": 38500.0,
        "buffett_base_pct": 148.0,
        "favored_bull": "半導體設備、精密機械、商社與出口製造業",
        "favored_bear": "內需零售、食品與鐵路公用事業",
        "reason_bull": (
            "日圓匯率相對偏弱與企業治理改革推動庫藏股與股東回饋，使半導體設備、機械與"
            "綜合商社具備較強的外資與企業重整題材。"
        ),
        "reason_bear": (
            "若日圓升值或全球景氣放緩，出口導向製造業承壓，市場較易轉向受惠於國內消費與"
            "成本結構較穩定的內需防禦類股。"
        ),
        "sector_weights_bull": [36, 24, 17, 13, 10],
        "sector_weights_bear": [15, 16, 15, 28, 26],
        "sector_share": [28, 16, 26, 21, 9],
        "core_sectors": ["科技／AI／半導體", "能源／原物料／工業"],
        "outlook": (
            "日本股市受惠於企業治理改善、資本效率提升與半導體設備、精密機械競爭力；"
            "後續觀察重點為日圓匯率走勢、央行貨幣政策步調與全球製造業資本支出。"
        ),
        "strengths": "半導體設備與精密工業材料底蘊深厚、企業治理與股東回饋改善。",
        "weaknesses": "對日圓匯率波動與外需循環高度連動，匯率升值易壓抑出口股。",
    },
    "UK_FTSE100": {
        "sym": "^FTSE",
        "name": "英國富時100 (FTSE 100)",
        "group": "EU",
        "close_cst": "00:30",
        "wb": "GBR",
        "bm_iso": "GBR",
        "buffett_base_pt": 8250.0,
        "buffett_base_pct": 106.0,
        "favored_bull": "能源巨頭、礦業與原物料、大型銀行",
        "favored_bear": "製藥醫療、煙草與民生必需消費",
        "reason_bull": (
            "富時 100 權重高度集中在能源、礦業與大型金融機構，油價與大宗商品價格或"
            "高息環境支撐時，能源與原物料類股表現相對突出。"
        ),
        "reason_bear": (
            "當全球成長趨緩或油價劇烈波動時，跨國製藥與民生必需消費股因股息穩定、抗景氣"
            "循環特性而較受青睞。"
        ),
        "sector_weights_bull": [24, 34, 20, 12, 10],
        "sector_weights_bear": [12, 16, 14, 31, 27],
        "sector_share": [8, 24, 31, 24, 13],
        "core_sectors": [
            "金融／保險／高息",
            "能源／原物料／工業",
            "消費／醫藥／內需",
        ],
        "outlook": (
            "富時 100 具備高股息特性與能源、礦業、大型金融及跨國製藥權重，在通膨黏性或"
            "大宗商品支撐期具防禦與配息優勢；惟高成長科技比重相對較低。"
        ),
        "strengths": "股息殖利率具吸引力，能源、礦業、金融與製藥龍頭防禦性佳。",
        "weaknesses": "缺乏大型高成長科技權值，長線資本利得爆發力相對溫和。",
    },
    "Germany_DAX": {
        "sym": "^GDAXI",
        "name": "德國DAX (DAX)",
        "group": "EU",
        "close_cst": "00:30",
        "wb": "DEU",
        "bm_iso": "EUZ",
        "buffett_base_pt": 19200.0,
        "buffett_base_pct": 54.0,
        "favored_bull": "工業自動化、企業軟體、航太國防與大型金融",
        "favored_bear": "公用事業、電信與醫療保健",
        "reason_bull": (
            "歐洲工業升級、國防與基礎建設支出以及企業數位化需求，使工業製造、軟體與"
            "金融龍頭在景氣回溫階段具備較高彈性。"
        ),
        "reason_bear": (
            "德國製造業對歐元區與全球外貿敏感度高，當景氣與能源成本承壓時，公用事業與"
            "醫療保健等防禦族群相對具支撐力。"
        ),
        "sector_weights_bull": [30, 27, 19, 14, 10],
        "sector_weights_bear": [14, 15, 15, 30, 26],
        "sector_share": [18, 21, 31, 18, 12],
        "core_sectors": ["能源／原物料／工業", "金融／保險／高息"],
        "outlook": (
            "德國 DAX 兼具工業製造、企業軟體與金融保險龍頭，隨歐洲國防基建與企業數位化"
            "投資推進具備修復潛力；前瞻需留意歐洲能源成本與全球貿易需求變化。"
        ),
        "strengths": "工業製造、自動化與企業軟體龍頭競爭力強，估值相對合理。",
        "weaknesses": "對歐洲景氣、能源價格與全球出口需求敏感度高。",
    },
    "France_CAC40": {
        "sym": "^FCHI",
        "name": "法國CAC40 (CAC 40)",
        "group": "EU",
        "close_cst": "00:30",
        "wb": "FRA",
        "bm_iso": "EUZ",
        "buffett_base_pt": 7500.0,
        "buffett_base_pct": 102.0,
        "favored_bull": "精品奢侈品、航太國防、電機與工業集團",
        "favored_bear": "公用事業、水電能源與大型民生集團",
        "reason_bull": (
            "CAC 40 擁有全球具定價權的精品集團與航太／工業巨頭，在消費信心回升或全球"
            "航太與國防訂單擴張時，高毛利品牌與工業類股較具優勢。"
        ),
        "reason_bear": (
            "精品消費具高度景氣循環敏感度，當市場轉向保守或宏觀需求放緩時，公用事業與"
            "防禦性現金流類股相對穩健。"
        ),
        "sector_weights_bull": [35, 25, 16, 14, 10],
        "sector_weights_bear": [15, 14, 15, 30, 26],
        "sector_share": [12, 18, 28, 30, 12],
        "core_sectors": ["消費／醫藥／內需", "能源／原物料／工業"],
        "outlook": (
            "法國 CAC 40 集中在精品消費、航太國防、電機與工業集團，全球高端消費與航太"
            "訂單回溫將成為主要動能；需留意全球可支配消費力道與財政政策變數。"
        ),
        "strengths": "精品奢侈品與航太工業品牌護城河深，高毛利龍頭集中。",
        "weaknesses": "精品與循環性消費對全球景氣放緩較敏感。",
    },
    "Canada_TSX": {
        "sym": "^GSPTSE",
        "name": "加拿大TSX (S&P/TSX)",
        "group": "US",
        "close_cst": "05:00",
        "wb": "CAN",
        "bm_iso": "CAN",
        "buffett_base_pt": 24500.0,
        "buffett_base_pct": 142.0,
        "favored_bull": "能源開採、金屬礦業與大型金融銀行",
        "favored_bear": "公用事業、電信與民生必需消費",
        "reason_bull": (
            "加股結構以金融、能源與原物料為主，原油與貴金屬／基本金屬行情走強時，能源與"
            "礦業類股直接受惠，銀行股亦受惠於資本市場與信貸活動。"
        ),
        "reason_bear": (
            "當大宗商品價格回檔或市場避險升溫時，高股息電信與公用事業板塊較能提供下檔"
            "股息保護。"
        ),
        "sector_weights_bull": [22, 35, 21, 12, 10],
        "sector_weights_bear": [12, 16, 15, 31, 26],
        "sector_share": [10, 32, 35, 11, 12],
        "core_sectors": ["金融／保險／高息", "能源／原物料／工業"],
        "outlook": (
            "加拿大 TSX 以金融銀行、能源開採與金屬礦業為主軸，與原油及大宗商品週期高度"
            "相關；前瞻焦點在於原油價格、金屬行情與北美利率／貿易環境。"
        ),
        "strengths": "能源、礦業與大型銀行配息穩健，商品行情上行時受惠直接。",
        "weaknesses": "科技權重較低，大宗商品回檔時指數易受拖累。",
    },
    "Italy_FTSEMIB": {
        "sym": "FTSEMIB.MI",
        "name": "義大利MIB (FTSE MIB)",
        "group": "EU",
        "close_cst": "00:30",
        "wb": "ITA",
        "bm_iso": "EUZ",
        "buffett_base_pt": 34500.0,
        "buffett_base_pct": 39.0,
        "favored_bull": "銀行與保險金融、能源與工業基建",
        "favored_bear": "公用事業、電信與防禦型消費",
        "reason_bull": (
            "FTSE MIB 中銀行、保險與能源基建權重高，利差與股東配息回饋支撐金融股表現，"
            "能源與基建類股亦受惠於歐洲能源轉型與投資。"
        ),
        "reason_bear": (
            "金融類股對利率與景氣波動較敏感，當市場轉趨謹慎時，公用事業與防禦型類股相對"
            "抗跌。"
        ),
        "sector_weights_bull": [25, 33, 20, 12, 10],
        "sector_weights_bear": [13, 15, 14, 32, 26],
        "sector_share": [7, 39, 27, 13, 14],
        "core_sectors": ["金融／保險／高息", "能源／原物料／工業"],
        "outlook": (
            "義大利 FTSE MIB 金融與能源公用事業占比高，股東回饋與股息支撐力道明顯；"
            "後續觀察歐洲利率路徑、銀行獲利續航力與歐元區景氣。"
        ),
        "strengths": "金融與高息權值占比高，股東配息與估值修復題材明確。",
        "weaknesses": "金融與景氣循環股比重高，市場波動時回檔幅度較易放大。",
    },
    "China_CSI300": {
        "sym": "000300.SS",
        "name": "中國滬深300 (CSI 300)",
        "group": "CN",
        "close_cst": "15:00",
        "wb": "CHN",
        "bm_iso": "CHN",
        "buffett_base_pt": 4000.0,
        "buffett_base_pct": 68.0,
        "favored_bull": "高端製造、AI 算力與半導體自主、新能源與消費龍頭",
        "favored_bear": "高股息銀行、公用事業與防禦型消費",
        "reason_bull": (
            "政策支持科技創新、高端製造升級與內需刺激，加上部分產業競爭秩序改善，有利"
            "具備技術與龍頭地位的企業獲利回升。"
        ),
        "reason_bear": (
            "在宏觀復甦節奏分化或外部不確定性升高時，現金流穩定、高股息的銀行與公用事業"
            "類股較具防禦吸引力。"
        ),
        "sector_weights_bull": [32, 24, 20, 15, 9],
        "sector_weights_bear": [14, 28, 15, 20, 23],
        "sector_share": [24, 24, 22, 19, 11],
        "core_sectors": [
            "科技／AI／半導體",
            "金融／保險／高息",
            "能源／原物料／工業",
        ],
        "outlook": (
            "中國滬深 300 涵蓋 A 股核心龍頭，兼具高端製造、科技自主與金融消費板塊；"
            "前瞻關鍵在於財政與產業政策落地成效、內需復甦力道與企業毛利率改善。"
        ),
        "strengths": "內需市場規模龐大，高端製造、新能源與科技自主政策支持度高。",
        "weaknesses": "內需復甦步調與外部經貿環境仍具變數，板塊輪動快。",
    },
    "HK_HSI": {
        "sym": "^HSI",
        "name": "香港恆生指數 (HSI)",
        "group": "HK",
        "close_cst": "16:00",
        "wb": "HKG",
        "bm_iso": "HKG",
        "buffett_base_pt": 22500.0,
        "buffett_base_pct": 125.0,
        "favored_bull": "大型科技與 AI 平台、金融保險、生醫與高息龍頭",
        "favored_bear": "公用事業、電信與高股息大型金融",
        "reason_bull": (
            "港股聚集大型網路科技、金融保險與中資龍頭，當資金回流或企業獲利與回購動能"
            "改善時，科技與金融權值股彈性較大。"
        ),
        "reason_bear": (
            "在流動性或外部波動升溫階段，高股息公用事業與大型金融權值較能發揮下檔緩衝"
            "作用。"
        ),
        "sector_weights_bull": [35, 27, 12, 16, 10],
        "sector_weights_bear": [15, 29, 10, 18, 28],
        "sector_share": [31, 33, 12, 14, 10],
        "core_sectors": ["科技／AI／半導體", "金融／保險／高息"],
        "outlook": (
            "香港恆生指數兼具金融、公用事業與大型科技／中資龍頭，估值與股息具一定吸引力；"
            "後續需關注跨境資金流向、科技與金融龍頭獲利表現及全球利率環境。"
        ),
        "strengths": "國際金融市場樞紐，大型科技與金融龍頭估值與股息具吸引力。",
        "weaknesses": "受外資流動性、利率環境與中資基本面預期影響較深，波動較高。",
    },
}

COMMODITY_CONFIG = {
    "WTI_Crude": {"sym": "CL=F", "group": "US"},
    "CBOE_OVX": {"sym": "^OVX", "group": "US"},
}

OFFICIAL_EXCHANGE_SOURCES = {
    "Taiwan_TAIEX": [
        "https://taiwanindex.com.tw/en/indexes/board/twse",
    ],
    "Japan_Nikkei225": [
        "https://quote.jpx.co.jp/jpxhp/main/index.aspx?F=e_real_index&qcode=101",
    ],
    "UK_FTSE100": [
        "https://www.londonstockexchange.com/en/indices/ftse-100",
    ],
    "Germany_DAX": [
        "https://live.deutsche-boerse.com/indices/dax",
    ],
    "France_CAC40": [
        "https://live.euronext.com/en/product/indices/FR0003500008-XPAR",
    ],
    "Italy_FTSEMIB": [
        "https://www.borsaitaliana.it/borsa/indici/indici-in-continua/dettaglio.html?indexCode=FTSEMIB&lang=en",
    ],
    "US_SP500": [
        "https://www.spglobal.com/spdji/en/indices/equity/sp-500/",
    ],
    "Canada_TSX": [
        "https://www.tsx.com/en/markets/equities/indices",
    ],
    "China_CSI300": [
        "https://www.csindex.com.cn/#/indices/family/detail?indexCode=000300",
    ],
    "HK_HSI": [
        "https://www.hsi.com.hk/eng/indexes/all-indexes/hsi",
    ],
}


def fetch_official_index_value(key):
  """當主要資料源數值與更新前相同或交易日未推進時，向當地官方股市／指數機構網頁搜尋最新指數。"""
  urls = OFFICIAL_EXCHANGE_SOURCES.get(key, [])
  headers = {
      "User-Agent": (
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
          "AppleWebKit/537.36 (KHTML, like Gecko) "
          "Chrome/126.0.0.0 Safari/537.36"
      ),
      "Accept-Language": "en-US,en;q=0.9,zh-TW;q=0.8",
  }
  patterns_by_key = {
      "Taiwan_TAIEX": [
          r"Capitalization Weighted Stock Index[^0-9]{0,60}([2345][0-9],[0-9]{3}\.[0-9]{2})",
          r"\b([2345][0-9],[0-9]{3}\.[0-9]{2})\b",
      ],
      "Japan_Nikkei225": [
          r"Nikkei\s*225[^0-9]{0,60}([34567][0-9],[0-9]{3}\.[0-9]{2})",
          r"\b([34567][0-9],[0-9]{3}\.[0-9]{2})\b",
      ],
      "UK_FTSE100": [
          r"FTSE\s*100[^0-9]{0,60}(1[0-9],[0-9]{3}\.[0-9]{2}|[789],[0-9]{3}\.[0-9]{2})",
      ],
      "Germany_DAX": [
          r"DAX[^0-9]{0,60}([123][0-9],[0-9]{3}\.[0-9]{2})",
      ],
      "France_CAC40": [
          r"CAC\s*40[^0-9]{0,60}([6789],[0-9]{3}\.[0-9]{2})",
      ],
      "Italy_FTSEMIB": [
          r"FTSE\s*MIB[^0-9]{0,60}([3456][0-9],[0-9]{3}\.[0-9]{2}|[3456][0-9]{4}\.[0-9]{2})",
      ],
      "US_SP500": [
          r"S&amp;P\s*500[^0-9]{0,60}([5678],[0-9]{3}\.[0-9]{2})",
          r"S&P\s*500[^0-9]{0,60}([5678],[0-9]{3}\.[0-9]{2})",
      ],
      "Canada_TSX": [
          r"S&amp;P/TSX[^0-9]{0,60}([234][0-9],[0-9]{3}\.[0-9]{2})",
          r"S&P/TSX[^0-9]{0,60}([234][0-9],[0-9]{3}\.[0-9]{2})",
      ],
      "China_CSI300": [
          r"000300[^0-9]{0,60}([3456],[0-9]{3}\.[0-9]{2})",
          r"CSI\s*300[^0-9]{0,60}([3456],[0-9]{3}\.[0-9]{2})",
      ],
      "HK_HSI": [
          r"Hang\s*Seng\s*Index[^0-9]{0,60}([123][0-9],[0-9]{3}\.[0-9]{2})",
          r"\b([123][0-9],[0-9]{3}\.[0-9]{2})\b",
      ],
  }
  for url in urls:
    try:
      req = urllib.request.Request(url, headers=headers)
      with urllib.request.urlopen(req, timeout=10) as resp:
        raw_html = resp.read().decode("utf-8", errors="ignore")
      clean_text = re.sub(r"<[^>]+>", " ", raw_html)
      clean_text = " ".join(clean_text.split())
      for pat in patterns_by_key.get(key, []):
        m = re.search(pat, clean_text, flags=re.IGNORECASE)
        if m:
          val = float(m.group(1).replace(",", ""))
          if val > 0:
            print(f"  [官方機構搜尋命中] {key} ({url}) -> {val}")
            return val
    except Exception as ex:
      print(f"  [官方機構搜尋略過] {key} ({url})：{ex}")
  return None


countries = list(MARKET_CONFIG.keys())

target_group = sys.argv[1].upper() if len(sys.argv) > 1 else "ALL"
now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
print(
    f"[{now_str}] 啟動分時段盤後自動更新任務 | 目標區域群組：{target_group}"
)

# 1. 讀取既有的每日開收盤 Excel 與個別市場更新時間紀錄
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
  raise ValueError(
      f"無效的區域代碼：{target_group}，請使用 ALL, TW, JP, EU, US, CN, HK"
  )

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

    old_series = (
        daily_close_df[key].dropna()
        if (not daily_close_df.empty and key in daily_close_df.columns)
        else pd.Series(dtype=float)
    )
    prev_date = str(old_series.index[-1]) if len(old_series) > 0 else ""
    prev_close = float(old_series.iloc[-1]) if len(old_series) > 0 else None

    new_date = str(c_s.index[-1])
    new_close = float(c_s.iloc[-1])
    used_official = False

    if (
        key in MARKET_CONFIG
        and prev_close is not None
        and (abs(new_close - prev_close) < 1e-6 or new_date == prev_date)
    ):
      print(
          f"偵測到 {key} 數值/日期與更新前相同 ({new_date}: {new_close})，"
          "啟動當地官方股市機構搜尋..."
      )
      official_val = fetch_official_index_value(key)
      if official_val is not None:
        target_dt = (
            datetime.now().strftime("%Y-%m-%d")
            if new_date == prev_date
            else new_date
        )
        c_s.loc[target_dt] = official_val
        if target_dt not in o_s.index:
          o_s.loc[target_dt] = official_val
        used_official = True

    daily_open_df = daily_open_df.reindex(daily_open_df.index.union(o_s.index))
    daily_close_df = daily_close_df.reindex(
        daily_close_df.index.union(c_s.index)
    )
    daily_open_df.loc[o_s.index, key] = o_s
    daily_close_df.loc[c_s.index, key] = c_s

    if used_official:
      sync_timestamps[key] = f"{now_str} (官方機構/最新日:{c_s.index[-1]})"
    else:
      sync_timestamps[key] = f"{now_str} (最新日:{c_s.index[-1]})"
  except Exception as e:
    print(f"警告：抓取 {key} ({sym}) 時發生異常：{e}")

daily_open_df = daily_open_df.sort_index().ffill()
daily_close_df = daily_close_df.sort_index().ffill()

with open(state_json_path, "w", encoding="utf-8") as f:
  json.dump(sync_timestamps, f, ensure_ascii=False, indent=2)


# 2.5 抓取台灣、G7 與中港近期經濟成長率 (GDP)、大麥克指數與動態巴菲特指數
def fetch_macro_and_valuation_data(daily_close_df):
  print("正在同步台灣、G7 與中港近期經濟成長率、大麥克指數與巴菲特指數...")
  gdp_latest = {
      "Taiwan_TAIEX": {
          "latest_rate": 14.39,
          "period": "2026 Q3 (主計總處)",
          "forecast_2026": 13.28,
          "history": {
              "2022": 2.68,
              "2023": 1.12,
              "2024": 4.59,
              "2025": 4.85,
              "2026(F)": 13.28,
          },
      },
      "US_SP500": {
          "latest_rate": 2.80,
          "period": "2026 Q3 年化季增率",
          "forecast_2026": 2.60,
          "history": {
              "2022": 2.51,
              "2023": 2.89,
              "2024": 2.80,
              "2025": 2.45,
              "2026(F)": 2.60,
          },
      },
      "Japan_Nikkei225": {
          "latest_rate": 1.10,
          "period": "2026 Q3 年化季增率",
          "forecast_2026": 1.05,
          "history": {
              "2022": 0.94,
              "2023": 1.68,
              "2024": 0.15,
              "2025": 1.15,
              "2026(F)": 1.05,
          },
      },
      "UK_FTSE100": {
          "latest_rate": 1.30,
          "period": "2026 Q3 年增率",
          "forecast_2026": 1.40,
          "history": {
              "2022": 4.84,
              "2023": 0.34,
              "2024": 0.95,
              "2025": 1.35,
              "2026(F)": 1.40,
          },
      },
      "Germany_DAX": {
          "latest_rate": 0.60,
          "period": "2026 Q3 年增率",
          "forecast_2026": 0.85,
          "history": {
              "2022": 1.37,
              "2023": -0.31,
              "2024": -0.20,
              "2025": 0.55,
              "2026(F)": 0.85,
          },
      },
      "France_CAC40": {
          "latest_rate": 1.20,
          "period": "2026 Q3 年增率",
          "forecast_2026": 1.15,
          "history": {
              "2022": 2.57,
              "2023": 0.94,
              "2024": 1.12,
              "2025": 1.05,
              "2026(F)": 1.15,
          },
      },
      "Canada_TSX": {
          "latest_rate": 1.85,
          "period": "2026 Q3 年化季增率",
          "forecast_2026": 1.90,
          "history": {
              "2022": 4.19,
              "2023": 1.53,
              "2024": 1.50,
              "2025": 1.80,
              "2026(F)": 1.90,
          },
      },
      "Italy_FTSEMIB": {
          "latest_rate": 0.80,
          "period": "2026 Q3 年增率",
          "forecast_2026": 0.85,
          "history": {
              "2022": 4.71,
              "2023": 0.72,
              "2024": 0.70,
              "2025": 0.78,
              "2026(F)": 0.85,
          },
      },
      "China_CSI300": {
          "latest_rate": 4.80,
          "period": "2026 Q3 年增率",
          "forecast_2026": 4.75,
          "history": {
              "2022": 3.00,
              "2023": 5.20,
              "2024": 5.00,
              "2025": 4.90,
              "2026(F)": 4.75,
          },
      },
      "HK_HSI": {
          "latest_rate": 2.90,
          "period": "2026 Q3 年增率",
          "forecast_2026": 2.85,
          "history": {
              "2022": -3.70,
              "2023": 3.20,
              "2024": 2.50,
              "2025": 2.80,
              "2026(F)": 2.85,
          },
      },
  }

  try:
    wb_codes = "USA;JPN;GBR;DEU;FRA;CAN;ITA;CHN;HKG"
    wb_url = f"https://api.worldbank.org/v2/country/{wb_codes}/indicator/NY.GDP.MKTP.KD.ZG?format=json&date=2021:2025&per_page=150"
    req = urllib.request.urlopen(wb_url, timeout=8)
    wb_data = json.loads(req.read().decode("utf-8"))
    if isinstance(wb_data, list) and len(wb_data) > 1:
      iso_to_key = {v["wb"]: k for k, v in MARKET_CONFIG.items()}
      for item in wb_data[1]:
        iso3 = item.get("countryiso3code")
        yr = item.get("date")
        val = item.get("value")
        if iso3 in iso_to_key and val is not None:
          ck = iso_to_key[iso3]
          gdp_latest[ck]["history"][yr] = round(float(val), 2)
  except Exception as e:
    print(f"World Bank GDP API 略過，使用內建最新數據：{e}")

  big_mac_map = {
      "US_SP500": {"dollar_price": 6.22, "usd_raw": 0.0, "date": "2026-07"},
      "Taiwan_TAIEX": {"dollar_price": 2.48, "usd_raw": -60.1, "date": "2026-07"},
      "Japan_Nikkei225": {"dollar_price": 3.25, "usd_raw": -47.7, "date": "2026-07"},
      "UK_FTSE100": {"dollar_price": 7.40, "usd_raw": 19.0, "date": "2026-07"},
      "Germany_DAX": {"dollar_price": 7.08, "usd_raw": 13.8, "date": "2026-07"},
      "France_CAC40": {"dollar_price": 7.08, "usd_raw": 13.8, "date": "2026-07"},
      "Canada_TSX": {"dollar_price": 5.65, "usd_raw": -9.2, "date": "2026-07"},
      "Italy_FTSEMIB": {"dollar_price": 7.08, "usd_raw": 13.8, "date": "2026-07"},
      "China_CSI300": {"dollar_price": 3.55, "usd_raw": -42.9, "date": "2026-07"},
      "HK_HSI": {"dollar_price": 3.30, "usd_raw": -46.9, "date": "2026-07"},
  }
  try:
    bm_url = "https://raw.githubusercontent.com/TheEconomist/big-mac-data/master/output-data/big-mac-full-index.csv"
    bm_df = pd.read_csv(bm_url)
    latest_bm_date = bm_df["date"].max()
    bm_sub = bm_df[bm_df["date"] == latest_bm_date].set_index("iso_a3")
    for k, info in MARKET_CONFIG.items():
      iso = info["bm_iso"]
      if iso in bm_sub.index:
        row = bm_sub.loc[iso]
        if isinstance(row, pd.DataFrame):
          row = row.iloc[-1]
        big_mac_map[k] = {
            "dollar_price": round(float(row["dollar_price"]), 2),
            "usd_raw": round(float(row["USD_raw"]) * 100, 1),
            "date": str(latest_bm_date)[:7],
        }
  except Exception as e:
    print(f"大麥克指數 CSV 抓取略過，使用內建最新數據：{e}")

  buffett_map = {}
  for k in countries:
    c_close = float(daily_close_df[k].dropna().iloc[-1])
    base_pt = MARKET_CONFIG[k]["buffett_base_pt"]
    base_pct = MARKET_CONFIG[k]["buffett_base_pct"]
    ratio = round(base_pct * (c_close / base_pt), 1)
    if ratio >= 150:
      status, badge = "嚴重高估 (>150%)", "badge-danger"
    elif ratio >= 115:
      status, badge = "溫和高估 (115~150%)", "badge-warn"
    else:
      status, badge = "合理估值區間 (<115%)", "badge-success"
    buffett_map[k] = {"ratio": ratio, "status": status, "badge": badge}

  fred_extra = {"fedfunds": 4.25, "dtwexbgs": 126.5}
  try:
    ff = pd.read_csv(
        "https://fred.stlouisfed.org/graph/fredgraph.csv?id=FEDFUNDS"
    ).dropna()
    fred_extra["fedfunds"] = round(float(ff.iloc[-1, 1]), 2)
    usd = pd.read_csv(
        "https://fred.stlouisfed.org/graph/fredgraph.csv?id=DTWEXBGS"
    )
    usd = usd[usd.iloc[:, 1] != "."].dropna()
    fred_extra["dtwexbgs"] = round(float(usd.iloc[-1, 1]), 2)
  except Exception:
    pass

  return {
      "gdp": gdp_latest,
      "big_mac": big_mac_map,
      "buffett": buffett_map,
      "fred_extra": fred_extra,
  }


macro_payload = fetch_macro_and_valuation_data(daily_close_df)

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
      "最新GDP成長率(%)": macro_payload["gdp"][c]["latest_rate"],
      "巴菲特指數(%)": macro_payload["buffett"][c]["ratio"],
      "大麥克匯率偏差(%)": macro_payload["big_mac"][c]["usd_raw"],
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
    "sector_labels": SECTOR_LABELS,
    "countries": {},
}

for c in countries:
  y_ret = (
      close_df[c].pct_change().shift(-1).loc[train_X.index]
      if c in close_df.columns
      else pd.Series(dtype=float)
  )
  y_bear = (
      bear12_df[c].shift(-1).loc[train_X.index]
      if c in bear12_df.columns
      else pd.Series(dtype=float)
  )
  valid_idx = y_ret.dropna().index.intersection(y_bear.dropna().index)

  if len(valid_idx) >= 12:
    X_v = scaler.transform(train_X.loc[valid_idx])
    reg = Ridge(alpha=10.0).fit(X_v, y_ret.loc[valid_idx])
    res_std = float(np.std(y_ret.loc[valid_idx] - reg.predict(X_v)))
    clf = LogisticRegression(C=1.0).fit(X_v, y_bear.loc[valid_idx])
    reg_coef = reg.coef_.tolist()
    reg_intercept = float(reg.intercept_)
    clf_coef = clf.coef_[0].tolist()
    clf_intercept = float(clf.intercept_[0])
  else:
    base_reg = model_params["countries"].get(
        "Taiwan_TAIEX",
        {
            "reg_coef": [0.02, -0.01, -0.005, -0.005],
            "reg_intercept": 0.004,
            "res_std": 0.045,
            "clf_coef": [-0.3, 0.25, 0.2, 0.2],
            "clf_intercept": -1.2,
        },
    )
    reg_coef = base_reg["reg_coef"]
    reg_intercept = base_reg["reg_intercept"]
    res_std = base_reg["res_std"]
    clf_coef = base_reg["clf_coef"]
    clf_intercept = base_reg["clf_intercept"]

  model_params["countries"][c] = {
      "name": MARKET_CONFIG[c]["name"],
      "latest_close": (
          float(close_df[c].iloc[-1])
          if c in close_df.columns
          else float(daily_close_df[c].dropna().iloc[-1])
      ),
      "cagr": (
          float(stats_df.loc[c, "年化報酬率 (CAGR)"])
          if c in stats_df.index
          else 0.075
      ),
      "vol": float(stats_df.loc[c, "年化波動率"]) if c in stats_df.index else 0.19,
      "mdd": (
          float(stats_df.loc[c, "最大回撤 (MDD)"])
          if c in stats_df.index
          else -0.35
      ),
      "corr_us": (
          float(corr_df.loc[c, "US_SP500"])
          if (c in corr_df.index and "US_SP500" in corr_df.columns)
          else 0.55
      ),
      "sector_share": MARKET_CONFIG[c]["sector_share"],
      "core_sectors": MARKET_CONFIG[c]["core_sectors"],
      "outlook": MARKET_CONFIG[c]["outlook"],
      "strengths": MARKET_CONFIG[c]["strengths"],
      "weaknesses": MARKET_CONFIG[c]["weaknesses"],
      "reg_coef": reg_coef,
      "reg_intercept": reg_intercept,
      "res_std": res_std,
      "clf_coef": clf_coef,
      "clf_intercept": clf_intercept,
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
  prev_open = float(daily_open_df[c].dropna().iloc[-2])
  c_date = daily_close_df[c].dropna().index[-1]
  prev_date = daily_close_df[c].dropna().index[-2]

  day_chg = ((c_close - c_prev) / c_prev) * 100
  day_diff_pt = c_close - c_prev
  intraday_diff_pt = c_close - c_open
  intraday_pct = ((c_close - c_open) / c_open) * 100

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
    favored_sectors = MARKET_CONFIG[c]["favored_bear"]
    sector_reason = MARKET_CONFIG[c]["reason_bear"]
    sector_weights = MARKET_CONFIG[c]["sector_weights_bear"]
  elif pred_ret >= 0.008 and bear_prob < 0.30:
    sig = "多頭延續 (偏多看待)"
    badge = "badge-success"
    favored_sectors = MARKET_CONFIG[c]["favored_bull"]
    sector_reason = MARKET_CONFIG[c]["reason_bull"]
    sector_weights = MARKET_CONFIG[c]["sector_weights_bull"]
  else:
    sig = "區間震盪 (中性觀望)"
    badge = "badge-warn"
    favored_sectors = (
        f"{MARKET_CONFIG[c]['favored_bull'].split('、')[0]} 與 "
        f"{MARKET_CONFIG[c]['favored_bear'].split('、')[0]}"
    )
    sector_reason = (
        "目前多空與波動訊號處於中性震盪區間，資金兼具成長題材與防禦配置需求，"
        "建議採均衡配置並留意單日開收振幅與成交量能變化。"
    )
    sector_weights = [
        round((a + b) / 2)
        for a, b in zip(
            MARKET_CONFIG[c]["sector_weights_bull"],
            MARKET_CONFIG[c]["sector_weights_bear"],
        )
    ]

  if intraday_diff_pt > 0:
    intraday_trend = (
        f"開低走高／盤中偏多（開盤 {c_open:,.2f} → 收盤 {c_close:,.2f}，"
        f"開收變動 +{intraday_diff_pt:,.2f} 點 / +{intraday_pct:.2f}%）"
    )
  elif intraday_diff_pt < 0:
    intraday_trend = (
        f"開高走低／盤中承壓（開盤 {c_open:,.2f} → 收盤 {c_close:,.2f}，"
        f"開收變動 {intraday_diff_pt:,.2f} 點 / {intraday_pct:.2f}%）"
    )
  else:
    intraday_trend = (
        f"開收持平（開盤 {c_open:,.2f} → 收盤 {c_close:,.2f}，變動 0.00 點）"
    )

  if day_diff_pt > 0:
    vs_prev_text = (
        f"較前一日（{prev_date} 收盤 {c_prev:,.2f}）上漲 "
        f"+{day_diff_pt:,.2f} 點（+{day_chg:.2f}%）"
    )
  elif day_diff_pt < 0:
    vs_prev_text = (
        f"較前一日（{prev_date} 收盤 {c_prev:,.2f}）下跌 "
        f"{day_diff_pt:,.2f} 點（{day_chg:.2f}%）"
    )
  else:
    vs_prev_text = f"較前一日（{prev_date} 收盤 {c_prev:,.2f}）持平（0.00%）"

  daily_live_payload["markets"][c] = {
      "name": MARKET_CONFIG[c]["name"],
      "close_cst": MARKET_CONFIG[c]["close_cst"],
      "latest_date": c_date,
      "prev_date": prev_date,
      "prev_open": round(prev_open, 2),
      "prev_close": round(c_prev, 2),
      "sync_time": sync_timestamps.get(c, now_str),
      "open": round(c_open, 2),
      "close": round(c_close, 2),
      "day_chg_pct": round(day_chg, 2),
      "day_diff_pt": round(day_diff_pt, 2),
      "intraday_diff_pt": round(intraday_diff_pt, 2),
      "intraday_pct": round(intraday_pct, 2),
      "intraday_trend": intraday_trend,
      "vs_prev_text": vs_prev_text,
      "favored_sectors": favored_sectors,
      "sector_reason": sector_reason,
      "sector_weights": sector_weights,
      "sector_share": MARKET_CONFIG[c]["sector_share"],
      "core_sectors": MARKET_CONFIG[c]["core_sectors"],
      "outlook": MARKET_CONFIG[c]["outlook"],
      "strengths": MARKET_CONFIG[c]["strengths"],
      "weaknesses": MARKET_CONFIG[c]["weaknesses"],
      "pred_ret_pct": round(pred_ret * 100, 2),
      "target_pt": round(target_pt, 2),
      "bear_prob_pct": round(bear_prob * 100, 1),
      "signal": sig,
      "badge": badge,
      "recent_open": daily_open_df[c].iloc[-60:].round(2).tolist(),
      "recent_close": daily_close_df[c].iloc[-60:].round(2).tolist(),
  }

history_countries = [c for c in countries if c in close_df.columns]
history_data = {
    "dates": master_df.index.tolist(),
    "wti": master_df["WTISPLC"].round(2).fillna(0).tolist(),
    "wti_rv": master_df["WTI_Realized_Vol"].round(2).fillna(0).tolist(),
    "ovx": master_df["CBOE_OVX"].round(2).fillna(-1).tolist(),
    "close": {c: close_df[c].round(2).tolist() for c in history_countries},
    "ret": {
        c: (ret_df[c] * 100).round(2).tolist() for c in history_countries
    },
    "dd12": {
        c: (dd12_df[c] * 100).round(2).tolist() for c in history_countries
    },
    "dd_cum": {
        c: (dd_cum_df[c] * 100).round(2).tolist() for c in history_countries
    },
}

json_models = json.dumps(model_params, ensure_ascii=False)
json_history = json.dumps(history_data, ensure_ascii=False)
json_daily = json.dumps(daily_live_payload, ensure_ascii=False)
json_macro = json.dumps(macro_payload, ensure_ascii=False)

html_content = f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>台股、G7 與中港股市量化預測與總經估值自動更新儀表板</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<style>
  :root {{
    --primary: #1b365d; --secondary: #2b547e; --accent: #0ea5e9;
    --bg: #f1f5f9; --card: #ffffff; --text: #1e293b; --muted: #64748b;
    --up: #dc2626; --down: #16a34a;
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
  .btn-tab.active-macro {{ background: #6d28d9; color: white; border-color: #6d28d9; }}
  .btn-tab.active-sector {{ background: #0369a1; color: white; border-color: #0369a1; }}
  .btn-tab.active-compare {{ background: #0f766e; color: white; border-color: #0f766e; }}
  .btn-tab.active-green {{ background: #0f766e; color: white; border-color: #0f766e; }}
  .inputs-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; align-items: end; }}
  .field {{ display: flex; flex-direction: column; gap: 5px; }}
  .field label {{ font-size: 12.5px; font-weight: bold; color: var(--secondary); }}
  .field input, .field select {{ padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 14px; background: #fff; }}
  .btn-run {{ padding: 10px 18px; border-radius: 8px; border: none; background: var(--accent); color: white; font-weight: bold; cursor: pointer; }}
  .btn-stress {{ padding: 10px 14px; border-radius: 8px; border: 1px solid #fca5a5; background: #fef2f2; color: var(--up); font-weight: bold; cursor: pointer; }}
  .live-banner {{
    background: #fef2f2; border: 1px solid #fecaca; border-left: 5px solid #dc2626;
    border-radius: 8px; padding: 14px 18px; font-size: 13.5px; color: #7f1d1d;
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;
  }}
  .macro-banner {{
    background: #f5f3ff; border: 1px solid #ddd6fe; border-left: 5px solid #6d28d9;
    border-radius: 8px; padding: 14px 18px; font-size: 13.5px; color: #4c1d95;
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;
  }}
  .sector-banner {{
    background: #f0f9ff; border: 1px solid #bae6fd; border-left: 5px solid #0284c7;
    border-radius: 8px; padding: 14px 18px; font-size: 13.5px; color: #0c4a6e;
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;
  }}
  .compare-banner {{
    background: #f0fdfa; border: 1px solid #99f6e4; border-left: 5px solid #0f766e;
    border-radius: 8px; padding: 14px 18px; font-size: 13.5px; color: #134e4a;
  }}
  .multi-country-checks {{
    display: flex; flex-wrap: wrap; gap: 10px; margin-top: 10px;
  }}
  .chk-pill {{
    display: inline-flex; align-items: center; gap: 6px; padding: 6px 11px;
    border-radius: 999px; background: #ffffff; border: 1px solid #5eead4;
    font-size: 12.5px; font-weight: 600; cursor: pointer; color: #0f172a;
  }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 20px; }}
  .kpi-card {{ background: var(--card); border-radius: 12px; padding: 16px 20px; border: 1px solid var(--border); }}
  .kpi-title {{ font-size: 12.5px; color: var(--muted); font-weight: bold; }}
  .kpi-val {{ font-size: 24px; font-weight: 800; margin: 6px 0 4px; color: var(--primary); }}
  .kpi-sub {{ font-size: 12px; color: var(--muted); }}
  .card {{ background: var(--card); border-radius: 12px; padding: 20px; border: 1px solid var(--border); margin-bottom: 20px; }}
  .card h2 {{ margin: 0 0 14px; font-size: 16.5px; color: var(--primary); border-left: 4px solid var(--accent); padding-left: 10px; }}
  .analysis-box {{ background: #f8fafc; border-left: 4px solid var(--primary); padding: 14px 18px; border-radius: 0 8px 8px 0; line-height: 1.75; font-size: 14px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{ background: var(--primary); color: white; padding: 10px 10px; text-align: right; }}
  th:first-child, td:first-child {{ text-align: left; }}
  td {{ padding: 10px 10px; border-bottom: 1px solid var(--border); text-align: right; }}
  tr.highlight-tw {{ background: #eff6ff; font-weight: bold; }}
  .badge {{ padding: 4px 9px; border-radius: 999px; font-size: 11.5px; font-weight: bold; display: inline-block; }}
  .badge-danger {{ background: #fee2e2; color: #b91c1c; }}
  .badge-success {{ background: #dcfce7; color: #15803d; }}
  .badge-warn {{ background: #fef3c7; color: #b45309; }}
  .chg-up {{ color: var(--up) !important; font-weight: bold; }}
  .chg-down {{ color: var(--down) !important; font-weight: bold; }}
  .chg-flat {{ color: var(--text) !important; font-weight: bold; }}
  .charts-two {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }}
  @media (max-width: 960px) {{ .charts-two {{ grid-template-columns: 1fr; }} }}
  .hidden {{ display: none !important; }}
</style>
</head>
<body>

<header>
  <div>
    <h1>台股、G7 與中港跨國股市量化預測與總經估值自動更新儀表板</h1>
    <div class="sub">整合分時段自動盤後更新、計量熊市預警、總經估值、當日開收／產業傾向與多國對比（漲紅／跌綠）</div>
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
        <span class="tab-label">1. 顯示與分析模式：</span>
        <button class="btn-tab" id="btnScopeSingle" onclick="setScope('SINGLE')">模式一：指定單一國家</button>
        <button class="btn-tab" id="btnScopeAll" onclick="setScope('ALL')">模式二：所有國家 (台+G7+中港)</button>
        <button class="btn-tab active-live" id="btnScopeDaily" onclick="setScope('DAILY')">模式三：每日分時段即時更新</button>
        <button class="btn-tab" id="btnScopeMacro" onclick="setScope('MACRO')">模式四：總經成長與估值指標</button>
        <button class="btn-tab" id="btnScopeSector" onclick="setScope('SECTOR')">模式五：當日開收趨勢與產業傾向</button>
        <button class="btn-tab" id="btnScopeCompare" onclick="setScope('COMPARE')">模式六：多國對比與單國產業前瞻</button>
      </div>
      <div class="tab-group" id="subFuncGroup">
        <span class="tab-label">2. 分析功能：</span>
        <button class="btn-tab active-green" id="btnFuncPredict" onclick="setFunc('PREDICT')">自訂情境輸入預測</button>
        <button class="btn-tab" id="btnFuncHistory" onclick="setFunc('HISTORY')">特定年月歷史分析</button>
      </div>
    </div>

    <div id="dailyLiveRow" class="live-banner">
      <div>
        <strong>🟢 分時段盤後自動排程運作中：</strong>系統依據各地交易所實際收盤時間分批自動更新（<strong>台股 13:45、日股 14:45、中股 15:15、港股 16:15、歐股 01:15、美加原油 05:20</strong>）。
      </div>
      <div style="display:flex; gap:8px; align-items:center;">
        <label style="font-weight:bold;">檢視日線走勢市場：</label>
        <select id="dailySelectCountry" onchange="handleCountryChange(this.value)" style="padding:6px 10px; border-radius:6px; border:1px solid #fca5a5;"></select>
      </div>
    </div>

    <div id="macroRow" class="macro-banner hidden">
      <div>
        <strong>📊 台灣、G7 與中港總經暨估值指標庫：</strong>同步追蹤十大經濟體近期實質 GDP 成長率、動態巴菲特指數（總市值/GDP）與《經濟學人》大麥克指數（PPP 匯率偏差）。
      </div>
      <div style="display:flex; gap:8px; align-items:center;">
        <label style="font-weight:bold;">檢視焦點與 GDP 趨勢國家：</label>
        <select id="macroSelectCountry" onchange="handleCountryChange(this.value)" style="padding:6px 10px; border-radius:6px; border:1px solid #c4b5fd;"></select>
      </div>
    </div>

    <div id="sectorRow" class="sector-banner hidden">
      <div>
        <strong>🧭 當日開收趨勢與產業傾向分析：</strong>檢視最新交易日從開盤到收盤走勢、較前一日點位與漲跌幅變動，以及目前較傾向的產業與原因。
      </div>
      <div style="display:flex; gap:8px; align-items:center;">
        <label style="font-weight:bold;">檢視當日趨勢與產業國家：</label>
        <select id="sectorSelectCountry" onchange="handleCountryChange(this.value)" style="padding:6px 10px; border-radius:6px; border:1px solid #7dd3fc;"></select>
      </div>
    </div>

    <div id="compareRow" class="compare-banner hidden">
      <div>
        <strong>🔀 多國對比與單國產業前瞻：</strong>勾選 <strong>1 個國家</strong> 檢視該國產業佔比與前瞻；勾選 <strong>2 個以上國家</strong> 進行跨國對比，若主要產業趨勢重合將自動解析雙方優劣勢。
      </div>
      <div class="multi-country-checks" id="compareCheckboxes"></div>
    </div>

    <div class="inputs-grid hidden" style="margin-bottom: 14px;" id="singleCountryRow">
      <div class="field"><label id="countrySelectLabel">選擇焦點國家 / 指數（同步顯示最新收盤）</label><select id="selectCountry" onchange="handleCountryChange(this.value)"></select></div>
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
    <h2 id="tableTitle">台股、G7 與中港十大市場分時段開收盤與自動推測總表</h2>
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

  <div class="card hidden" id="macroExtraChartCard">
    <h2 id="chart3Title">《經濟學人》大麥克指數隱含匯率高估 / 低估幅度 (%)</h2>
    <canvas id="chart3" height="95"></canvas>
  </div>
</div>

<script>
const MODELS = {json_models};
const HISTORY = {json_history};
const DAILY = {json_daily};
const MACRO = {json_macro};
const COUNTRY_KEYS = Object.keys(MODELS.countries);

// 台股習慣：漲紅 (#dc2626)、跌綠 (#16a34a)
const COLOR_UP = '#dc2626';
const COLOR_DOWN = '#16a34a';
const COLOR_FLAT = '#1b365d';

let currentScope = 'DAILY';
let currentFunc = 'PREDICT';
let selectedCountryKey = 'Taiwan_TAIEX';
let compareSelectedKeys = ['Taiwan_TAIEX', 'China_CSI300'];
let chart1Instance = null;
let chart2Instance = null;
let chart3Instance = null;

function twColor(val) {{
  const n = Number(val);
  if (n > 0) return COLOR_UP;
  if (n < 0) return COLOR_DOWN;
  return COLOR_FLAT;
}}

function twClass(val) {{
  const n = Number(val);
  if (n > 0) return 'chg-up';
  if (n < 0) return 'chg-down';
  return 'chg-flat';
}}

function fmtSigned(val, decimals = 2, suffix = '') {{
  const n = Number(val);
  if (!Number.isFinite(n)) return '-';
  const sign = n > 0 ? '+' : '';
  return `${{sign}}${{n.toFixed(decimals)}}${{suffix}}`;
}}

function handleCountryChange(countryKey) {{
  selectedCountryKey = countryKey || 'Taiwan_TAIEX';
  const selC = document.getElementById('selectCountry');
  const selDailyC = document.getElementById('dailySelectCountry');
  const selMacroC = document.getElementById('macroSelectCountry');
  const selSectorC = document.getElementById('sectorSelectCountry');
  if (selC) selC.value = selectedCountryKey;
  if (selDailyC) selDailyC.value = selectedCountryKey;
  if (selMacroC) selMacroC.value = selectedCountryKey;
  if (selSectorC) selSectorC.value = selectedCountryKey;
  refreshDashboard();
}}

function renderCompareCheckboxes() {{
  const box = document.getElementById('compareCheckboxes');
  if (!box) return;
  box.innerHTML = COUNTRY_KEYS.map(k => {{
    const checked = compareSelectedKeys.includes(k) ? 'checked' : '';
    return `<label class="chk-pill"><input type="checkbox" value="${{k}}" ${{checked}} onchange="toggleCompareCountry('${{k}}', this.checked)"> ${{MODELS.countries[k].name}}</label>`;
  }}).join('');
}}

function toggleCompareCountry(key, isChecked) {{
  if (isChecked) {{
    if (!compareSelectedKeys.includes(key)) compareSelectedKeys.push(key);
  }} else {{
    compareSelectedKeys = compareSelectedKeys.filter(k => k !== key);
  }}
  if (compareSelectedKeys.length > 0) {{
    selectedCountryKey = compareSelectedKeys[compareSelectedKeys.length - 1];
  }}
  refreshDashboard();
}}

function init() {{
  document.getElementById('hdrUpdateTime').innerText = DAILY.update_timestamp;
  document.getElementById('hdrTradeDate').innerText = DAILY.latest_trade_date;

  const selC = document.getElementById('selectCountry');
  const selDailyC = document.getElementById('dailySelectCountry');
  const selMacroC = document.getElementById('macroSelectCountry');
  const selSectorC = document.getElementById('sectorSelectCountry');
  COUNTRY_KEYS.forEach(k => {{
    const opt1 = document.createElement('option'); opt1.value = k; opt1.innerText = MODELS.countries[k].name; selC.appendChild(opt1);
    const opt2 = document.createElement('option'); opt2.value = k; opt2.innerText = MODELS.countries[k].name; selDailyC.appendChild(opt2);
    const opt3 = document.createElement('option'); opt3.value = k; opt3.innerText = MODELS.countries[k].name; selMacroC.appendChild(opt3);
    const opt4 = document.createElement('option'); opt4.value = k; opt4.innerText = MODELS.countries[k].name; selSectorC.appendChild(opt4);
  }});
  renderCompareCheckboxes();

  const years = [...new Set(HISTORY.dates.map(d => d.slice(0, 4)))];
  const selY = document.getElementById('selYear');
  years.forEach(y => {{ const opt = document.createElement('option'); opt.value = y; opt.innerText = y + ' 年'; selY.appendChild(opt); }});
  selY.value = MODELS.latest_date.slice(0, 4);
  syncMonthOptions(MODELS.latest_date.slice(5, 7));

  document.getElementById('inTaiex').value = DAILY.markets['Taiwan_TAIEX'].close.toFixed(2);
  document.getElementById('inWti').value = DAILY.live_wti.toFixed(2);
  document.getElementById('inOvx').value = DAILY.live_ovx.toFixed(2);
  handleCountryChange('Taiwan_TAIEX');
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
  if (!['DAILY', 'MACRO', 'SECTOR', 'COMPARE'].includes(currentScope)) refreshDashboard();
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
  document.getElementById('btnScopeMacro').classList.toggle('active-macro', scope === 'MACRO');
  document.getElementById('btnScopeSector').classList.toggle('active-sector', scope === 'SECTOR');
  document.getElementById('btnScopeCompare').classList.toggle('active-compare', scope === 'COMPARE');

  const isDaily = (scope === 'DAILY');
  const isMacro = (scope === 'MACRO');
  const isSector = (scope === 'SECTOR');
  const isCompare = (scope === 'COMPARE');
  const hideSubControls = isDaily || isMacro || isSector || isCompare;

  document.getElementById('dailyLiveRow').classList.toggle('hidden', !isDaily);
  document.getElementById('macroRow').classList.toggle('hidden', !isMacro);
  document.getElementById('sectorRow').classList.toggle('hidden', !isSector);
  document.getElementById('compareRow').classList.toggle('hidden', !isCompare);
  document.getElementById('macroExtraChartCard').classList.toggle('hidden', !isMacro);
  document.getElementById('subFuncGroup').classList.toggle('hidden', hideSubControls);
  document.getElementById('singleCountryRow').classList.toggle('hidden', hideSubControls);

  const labelEl = document.getElementById('countrySelectLabel');
  if (labelEl) {{
    labelEl.innerText = (scope === 'SINGLE')
      ? '選擇指定分析國家 / 指數（中間同步顯示最新股市收盤）'
      : '選擇焦點顯示國家 / 指數（中間同步顯示最新股市收盤）';
  }}

  if (hideSubControls) {{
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
  if (!['DAILY', 'MACRO', 'SECTOR', 'COMPARE'].includes(currentScope)) {{
    document.getElementById('predictInputsRow').classList.toggle('hidden', func !== 'PREDICT');
    document.getElementById('historyInputsRow').classList.toggle('hidden', func !== 'HISTORY');
  }}
  refreshDashboard();
}}

function refreshDashboard() {{
  if (currentScope === 'DAILY') renderDailyLiveView();
  else if (currentScope === 'MACRO') renderMacroView();
  else if (currentScope === 'SECTOR') renderSectorTrendView();
  else if (currentScope === 'COMPARE') renderCompareAndOutlookView();
  else if (currentFunc === 'PREDICT') renderPredictView();
  else renderHistoryView();
}}

function renderCompareAndOutlookView() {{
  const activeKeys = compareSelectedKeys.length > 0 ? compareSelectedKeys : [selectedCountryKey || 'Taiwan_TAIEX'];
  const labels = MODELS.sector_labels || ['科技／AI／半導體', '金融／保險／高息', '能源／原物料／工業', '消費／醫藥／內需', '公用事業／防禦'];

  if (activeKeys.length === 1) {{
    const k = activeKeys[0];
    const cur = DAILY.markets[k] || DAILY.markets['Taiwan_TAIEX'];
    const shares = cur.sector_share || [25, 22, 20, 20, 13];
    const maxShare = Math.max(...shares);
    const topSector = labels[shares.indexOf(maxShare)];

    document.getElementById('kpiContainer').innerHTML = `
      <div class="kpi-card"><div class="kpi-title">${{cur.name}} 最新股市收盤指數</div><div class="kpi-val">${{cur.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{cur.latest_date}} | 單日：<span class="${{twClass(cur.day_chg_pct)}}">${{fmtSigned(cur.day_chg_pct, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">第一大權重板塊</div><div class="kpi-val" style="font-size:18px;">${{topSector}}</div><div class="kpi-sub">產業佔比約 ${{maxShare}}%</div></div>
      <div class="kpi-card"><div class="kpi-title">最新 GDP 成長率</div><div class="kpi-val" style="color:${{twColor(MACRO.gdp[k].latest_rate)}}">${{fmtSigned(MACRO.gdp[k].latest_rate, 2, '%')}}</div><div class="kpi-sub">${{MACRO.gdp[k].period}}</div></div>
      <div class="kpi-card"><div class="kpi-title">動態巴菲特指數</div><div class="kpi-val" style="color:${{MACRO.buffett[k].ratio >= 115 ? COLOR_UP : COLOR_DOWN}}">${{MACRO.buffett[k].ratio.toFixed(1)}}%</div><div class="kpi-sub">${{MACRO.buffett[k].status}}</div></div>
    `;

    document.getElementById('analysisTitle').innerText = `【模式六：${{cur.name}} 單國產業佔比與前瞻解析】`;
    const shareListHtml = labels.map((lb, i) => `<li><b>${{lb}}</b>：約 <b>${{shares[i]}}%</b></li>`).join('');
    document.getElementById('analysisText').innerHTML = `
      <strong>1. 股市產業結構與佔比分布（${{cur.name}}）：</strong>
      <ul style="margin:6px 0 10px 20px;">${{shareListHtml}}</ul>
      <strong>2. 市場前瞻與觀察重點：</strong>${{cur.outlook}}
    `;

    document.getElementById('allCountriesTableCard').classList.remove('hidden');
    document.getElementById('tableTitle').innerText = `${{cur.name}} 主要產業佔比明細表`;
    document.getElementById('tableHead').innerHTML = `<tr><th>產業板塊</th><th>估計佔比 (%)</th><th>目前盤勢傾向族群</th></tr>`;
    document.getElementById('tableBody').innerHTML = labels.map((lb, i) => `
      <tr class="${{i===shares.indexOf(maxShare)?'highlight-tw':''}}">
        <td>${{lb}}</td>
        <td><strong>${{shares[i]}}%</strong></td>
        <td style="text-align:left;">${{i === 0 ? cur.favored_sectors : '-'}}</td>
      </tr>
    `).join('');

    document.getElementById('chart1Title').innerText = `${{cur.name}} 產業結構佔比分布 (%)`;
    document.getElementById('chart2Title').innerText = `${{cur.name}} 近 30 個交易日收盤走勢`;
    if (chart1Instance) chart1Instance.destroy();
    if (chart2Instance) chart2Instance.destroy();

    chart1Instance = new Chart(document.getElementById('chart1'), {{
      type: 'bar',
      data: {{
        labels: labels,
        datasets: [{{
          label: '產業佔比 (%)',
          data: shares,
          backgroundColor: ['#0284c7', '#1d4ed8', '#d97706', '#16a34a', '#7c3aed']
        }}]
      }},
      options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
    }});

    chart2Instance = new Chart(document.getElementById('chart2'), {{
      type: 'line',
      data: {{
        labels: DAILY.recent_dates.slice(-30),
        datasets: [{{
          label: '收盤指數',
          data: cur.recent_close.slice(-30),
          borderColor: twColor(cur.day_chg_pct),
          backgroundColor: 'rgba(27,54,93,0.12)',
          borderWidth: 2,
          fill: true,
          tension: 0.25
        }}]
      }},
      options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
    }});
    return;
  }}

  // 兩個或以上國家進行對比
  const overlapSectors = labels.filter(lb => activeKeys.every(k => (DAILY.markets[k].core_sectors || []).includes(lb)));
  const nameListStr = activeKeys.map(k => `<b>${{DAILY.markets[k].name}}</b>`).join('、');
  const avgChg = activeKeys.reduce((s, k) => s + DAILY.markets[k].day_chg_pct, 0) / activeKeys.length;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">對比市場數量</div><div class="kpi-val">${{activeKeys.length}} 國</div><div class="kpi-sub">${{activeKeys.map(k => DAILY.markets[k].name.split(' ')[0]).join(' vs ')}}</div></div>
    <div class="kpi-card"><div class="kpi-title">重合核心產業數</div><div class="kpi-val">${{overlapSectors.length}} 項</div><div class="kpi-sub">${{overlapSectors.length > 0 ? overlapSectors.join('、') : '無完全重合板塊'}}</div></div>
    <div class="kpi-card"><div class="kpi-title">對比市場平均單日漲跌</div><div class="kpi-val" style="color:${{twColor(avgChg)}}">${{fmtSigned(avgChg, 2, '%')}}</div><div class="kpi-sub">依各國最新收盤計算</div></div>
    <div class="kpi-card"><div class="kpi-title">最新焦點市場收盤</div><div class="kpi-val">${{DAILY.markets[activeKeys[activeKeys.length - 1]].close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">${{DAILY.markets[activeKeys[activeKeys.length - 1]].name}}</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式六：跨國多選對比分析】已選 ${{activeKeys.length}} 個市場`;

  let overlapHtml = '';
  if (overlapSectors.length > 0) {{
    const swHtml = activeKeys.map(k => {{
      const m = DAILY.markets[k];
      return `<li><b>${{m.name}}</b> — 優勢：${{m.strengths}} ｜ 劣勢：${{m.weaknesses}}</li>`;
    }}).join('');
    overlapHtml = `
      <div style="margin-top:10px; padding:12px; background:#f0fdfa; border-radius:8px; border:1px solid #99f6e4;">
        <strong>主要產業趨勢重合（${{overlapSectors.join('、')}}）：</strong>
        <ul style="margin:6px 0 0 20px;">${{swHtml}}</ul>
      </div>
    `;
  }} else {{
    overlapHtml = `
      <div style="margin-top:10px; padding:12px; background:#fffbeb; border-radius:8px; border:1px solid #fde68a;">
        <strong>主要產業趨勢差異較大：</strong>所選 ${{nameListStr}} 在核心主導產業上無完全重合板塊，具備跨產業分散配置互補效果。
      </div>
    `;
  }}

  const eachSummary = activeKeys.map(k => {{
    const m = DAILY.markets[k];
    return `<li><b>${{m.name}}</b>：最新收盤 <b>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b>（單日 <span class="${{twClass(m.day_chg_pct)}}">${{fmtSigned(m.day_chg_pct, 2, '%')}}</span>），目前傾向 <b>${{m.favored_sectors}}</b>。</li>`;
  }}).join('');

  document.getElementById('analysisText').innerHTML = `
    <strong>1. 選定市場最新表現與傾向：</strong>
    <ul style="margin:6px 0 10px 20px;">${{eachSummary}}</ul>
    <strong>2. 產業趨勢重合與優劣勢解析：</strong>
    ${{overlapHtml}}
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "選定國家跨國對比總表（漲紅／跌綠）";
  document.getElementById('tableHead').innerHTML = `<tr><th>國家 / 市場</th><th>最新收盤價</th><th>單日漲跌幅</th><th>最新 GDP</th><th>巴菲特指數</th><th>優勢／劣勢摘要</th></tr>`;
  document.getElementById('tableBody').innerHTML = activeKeys.map(k => {{
    const m = DAILY.markets[k];
    const g = MACRO.gdp[k];
    const b = MACRO.buffett[k];
    return `<tr class="${{k===selectedCountryKey?'highlight-tw':''}}">
      <td>${{m.name}}</td>
      <td><strong>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td class="${{twClass(m.day_chg_pct)}}">${{fmtSigned(m.day_chg_pct, 2, '%')}}</td>
      <td class="${{twClass(g.latest_rate)}}">${{fmtSigned(g.latest_rate, 2, '%')}}</td>
      <td>${{b.ratio.toFixed(1)}}%</td>
      <td style="text-align:left; font-size:12px;">優：${{m.strengths}}／劣：${{m.weaknesses}}</td>
    </tr>`;
  }}).join('');

  document.getElementById('chart1Title').innerText = "選定國家產業結構佔比對比 (%)";
  document.getElementById('chart2Title').innerText = "選定國家最新單日漲跌幅對比 (%) [漲紅／跌綠]";
  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();

  const palette = ['#0284c7', '#7c3aed', '#d97706', '#0f766e', '#be123c', '#334155'];
  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'bar',
    data: {{
      labels: labels,
      datasets: activeKeys.map((k, idx) => ({{
        label: DAILY.markets[k].name.split(' ')[0],
        data: DAILY.markets[k].sector_share,
        backgroundColor: palette[idx % palette.length]
      }}))
    }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{
      labels: activeKeys.map(k => DAILY.markets[k].name.split(' ')[0]),
      datasets: [{{
        label: '單日漲跌幅 (%)',
        data: activeKeys.map(k => DAILY.markets[k].day_chg_pct),
        backgroundColor: activeKeys.map(k => twColor(DAILY.markets[k].day_chg_pct))
      }}]
    }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
}}

function renderSectorTrendView() {{
  const selK = selectedCountryKey || 'Taiwan_TAIEX';
  const cur = DAILY.markets[selK] || DAILY.markets['Taiwan_TAIEX'];
  const w = cur.sector_weights || [25, 22, 18, 18, 17];
  const labels = ['科技／成長核心', '金融／週期權值', '能源／原物料', '防禦／醫療內需', '高息／公用事業'];

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">${{cur.name}} 最新股市收盤指數</div><div class="kpi-val">${{cur.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{cur.latest_date}} | 開盤：${{cur.open.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div></div>
    <div class="kpi-card"><div class="kpi-title">當日開盤至收盤變動</div><div class="kpi-val" style="color:${{twColor(cur.intraday_diff_pt)}}">${{fmtSigned(cur.intraday_diff_pt, 2)}}</div><div class="kpi-sub">開收振幅：<span class="${{twClass(cur.intraday_pct)}}">${{fmtSigned(cur.intraday_pct, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">較前一日（${{cur.prev_date}}）變動</div><div class="kpi-val" style="color:${{twColor(cur.day_chg_pct)}}">${{fmtSigned(cur.day_chg_pct, 2, '%')}}</div><div class="kpi-sub">點數變動：<span class="${{twClass(cur.day_diff_pt)}}">${{fmtSigned(cur.day_diff_pt, 2, ' 點')}}</span> (前收 ${{cur.prev_close.toLocaleString(undefined, {{minimumFractionDigits:2}})}})</div></div>
    <div class="kpi-card"><div class="kpi-title">目前較傾向產業</div><div class="kpi-val" style="font-size:16px; line-height:1.35;">${{cur.favored_sectors}}</div><div class="kpi-sub">訊號：${{cur.signal}}</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式五：${{cur.name}} 當日開收趨勢、昨日變動與產業傾向研判】`;
  document.getElementById('analysisText').innerHTML = `
    <strong>1. 當天從開盤到收盤整體趨勢：</strong><b>${{cur.intraday_trend}}</b>。<br>
    <strong>2. 較昨天有何變動：</strong><b>${{cur.vs_prev_text}}</b>；目前油價 WTI 為 <b>$${{DAILY.live_wti.toFixed(2)}}</b>，CBOE OVX 波動率為 <b>${{DAILY.live_ovx.toFixed(2)}}</b>。<br>
    <strong>3. 目前較傾向何種產業及原因：</strong>目前盤勢與計量模型指向「<b>${{cur.signal}}</b>」，資金較傾向 <b>${{cur.favored_sectors}}</b>。原因在於：${{cur.sector_reason}}
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "十大市場當日開收變動、較昨日變動與目前傾向產業總表";
  document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>開盤價</th><th>最新收盤價</th><th>開收變動</th><th>較昨日變動</th><th>目前較傾向產業</th></tr>`;
  document.getElementById('tableBody').innerHTML = COUNTRY_KEYS.map(k => {{
    const m = DAILY.markets[k];
    return `<tr class="${{k===selK?'highlight-tw':''}}">
      <td>${{m.name}}</td>
      <td>${{m.open.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td>
      <td><strong>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td class="${{twClass(m.intraday_diff_pt)}}">${{fmtSigned(m.intraday_diff_pt, 2)}} (${{fmtSigned(m.intraday_pct, 2, '%')}})</td>
      <td class="${{twClass(m.day_diff_pt)}}">${{fmtSigned(m.day_diff_pt, 2)}} (${{fmtSigned(m.day_chg_pct, 2, '%')}})</td>
      <td style="text-align:left;">${{m.favored_sectors}}</td>
    </tr>`;
  }}).join('');

  document.getElementById('chart1Title').innerText = `${{cur.name}} 開盤價 vs 收盤價 vs 昨日收盤價對照（近 30 日）`;
  document.getElementById('chart2Title').innerText = `${{cur.name}} 目前產業資金傾向權重分布 (%)`;

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();

  const d30 = DAILY.recent_dates.slice(-30);
  const c30 = cur.recent_close.slice(-30);
  const o30 = cur.recent_open.slice(-30);
  const prev30 = c30.map((v, idx) => idx === 0 ? cur.prev_close : c30[idx - 1]);

  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{
      labels: d30,
      datasets: [
        {{ label: '當日收盤價', data: c30, borderColor: '#1b365d', backgroundColor: 'rgba(27,54,93,0.12)', borderWidth: 2.2, fill: true, tension: 0.2 }},
        {{ label: '當日開盤價', data: o30, borderColor: '#0ea5e9', borderWidth: 1.8, fill: false, tension: 0.2 }},
        {{ label: '前一日收盤價', data: prev30, borderColor: '#f59e0b', borderDash: [4, 4], borderWidth: 1.5, fill: false, tension: 0.2 }}
      ]
    }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{
      labels: labels,
      datasets: [{{
        label: '傾向配置權重 (%)',
        data: w,
        backgroundColor: ['#0284c7', '#1d4ed8', '#d97706', '#16a34a', '#7c3aed']
      }}]
    }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
}}

function renderMacroView() {{
  const selMacroK = selectedCountryKey || 'Taiwan_TAIEX';
  const curDaily = DAILY.markets[selMacroK] || DAILY.markets['Taiwan_TAIEX'];
  const selMacroGdp = MACRO.gdp[selMacroK];
  const selMacroBuf = MACRO.buffett[selMacroK];
  const selMacroBm = MACRO.big_mac[selMacroK];
  const selMacroName = MODELS.countries[selMacroK].name;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">${{selMacroName}} 最新股市收盤指數</div><div class="kpi-val">${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{curDaily.latest_date}} | 單日：<span class="${{twClass(curDaily.day_chg_pct)}}">${{fmtSigned(curDaily.day_chg_pct, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">${{selMacroName}} 最新 GDP 成長率</div><div class="kpi-val" style="color:${{twColor(selMacroGdp.latest_rate)}}">${{fmtSigned(selMacroGdp.latest_rate, 2, '%')}}</div><div class="kpi-sub">${{selMacroGdp.period}} | 全年預測：<span class="${{twClass(selMacroGdp.forecast_2026)}}">${{fmtSigned(selMacroGdp.forecast_2026, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">${{selMacroName}} 動態巴菲特指數</div><div class="kpi-val" style="color:${{selMacroBuf.ratio >= 115 ? COLOR_UP : COLOR_DOWN}}">${{selMacroBuf.ratio.toFixed(1)}}%</div><div class="kpi-sub"><span class="badge ${{selMacroBuf.badge}}">${{selMacroBuf.status}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">${{selMacroName}} 大麥克 PPP 偏差</div><div class="kpi-val" style="color:${{twColor(selMacroBm.usd_raw)}}">${{fmtSigned(selMacroBm.usd_raw, 1, '%')}}</div><div class="kpi-sub">美元換算價 $${{selMacroBm.dollar_price.toFixed(2)}} (基準美國 $${{MACRO.big_mac['US_SP500'].dollar_price.toFixed(2)}})</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式四：台灣、G7 與中港總體經濟成長率暨估值指標深度解析】焦點市場：${{selMacroName}}`;
  document.getElementById('analysisText').innerHTML = `
    <strong>1. 所選市場最新股市與成長動能（${{selMacroName}}）：</strong>最新股市收盤指數為 <b>${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點（單日 <b class="${{twClass(curDaily.day_chg_pct)}}">${{fmtSigned(curDaily.day_chg_pct, 2, '%')}}</b>），近期實質 GDP 成長率達 <b class="${{twClass(selMacroGdp.latest_rate)}}">${{fmtSigned(selMacroGdp.latest_rate, 2, '%')}}</b>（${{selMacroGdp.period}}，全年預測 <b class="${{twClass(selMacroGdp.forecast_2026)}}">${{fmtSigned(selMacroGdp.forecast_2026, 2, '%')}}</b>）。<br>
    <strong>2. 巴菲特指數與大麥克購買力平價（PPP）：</strong><b>${{selMacroName}}</b> 動態巴菲特指數為 <b>${{selMacroBuf.ratio.toFixed(1)}}%</b>（<b>${{selMacroBuf.status}}</b>），大麥克指數顯示相較美元購買力平價${{selMacroBm.usd_raw>=0?'高估':'低估'}} <b class="${{twClass(selMacroBm.usd_raw)}}">${{Math.abs(selMacroBm.usd_raw).toFixed(1)}}%</b>；聯準會基準利率維持於 <b>${{MACRO.fred_extra.fedfunds}}%</b>（廣義美元指數 <b>${{MACRO.fred_extra.dtwexbgs}}</b>）。
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "台灣、G7 與中港十大經濟體：近期經濟成長率、巴菲特指數與大麥克指數總表";
  document.getElementById('tableHead').innerHTML = `<tr><th>國家 / 市場</th><th>最新收盤指數</th><th>最新GDP成長率</th><th>數據期別</th><th>巴菲特指數 (市值/GDP)</th><th>巴菲特估值燈號</th><th>大麥克美元價</th><th>大麥克PPP匯率偏差</th></tr>`;
  document.getElementById('tableBody').innerHTML = COUNTRY_KEYS.map(k => {{
    const mName = MODELS.countries[k].name;
    const mClose = DAILY.markets[k].close;
    const g = MACRO.gdp[k];
    const b = MACRO.buffett[k];
    const bm = MACRO.big_mac[k];
    return `<tr class="${{k===selMacroK?'highlight-tw':''}}">
      <td>${{mName}}</td>
      <td><strong>${{mClose.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td class="${{twClass(g.latest_rate)}}">${{fmtSigned(g.latest_rate, 2, '%')}}</td>
      <td style="font-size:12px; color:var(--muted);">${{g.period}}</td>
      <td><strong>${{b.ratio.toFixed(1)}}%</strong></td>
      <td><span class="badge ${{b.badge}}">${{b.status}}</span></td>
      <td>$${{bm.dollar_price.toFixed(2)}}</td>
      <td class="${{twClass(bm.usd_raw)}}">${{fmtSigned(bm.usd_raw, 1, '%')}} (${{bm.usd_raw>=0?'高估':'低估'}})</td>
    </tr>`;
  }}).join('');

  const selMacroGdpChart = MACRO.gdp[selMacroK];
  document.getElementById('chart1Title').innerText = `${{selMacroName}} 近五年實質 GDP 成長率演變 (%)`;
  document.getElementById('chart2Title').innerText = "台灣、G7 與中港各國動態巴菲特指數對比 (%) [紅線為 150% 高估警戒]";
  document.getElementById('chart3Title').innerText = `《經濟學人》大麥克指數隱含匯率高估 / 低估幅度 (%) [資料期別: ${{selMacroBm.date}}]`;

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  if (chart3Instance) chart3Instance.destroy();

  const histYears = Object.keys(selMacroGdpChart.history);
  const histVals = Object.values(selMacroGdpChart.history);
  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{
      labels: histYears,
      datasets: [{{
        label: `${{selMacroName}} 實質 GDP 年增率 (%)`,
        data: histVals,
        borderColor: '#6d28d9',
        backgroundColor: 'rgba(109, 40, 217, 0.14)',
        borderWidth: 2.5,
        fill: true,
        tension: 0.25
      }}]
    }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{
      labels: COUNTRY_KEYS.map(k => MODELS.countries[k].name.split(' ')[0]),
      datasets: [
        {{
          label: '巴菲特指數 (總市值/GDP %)',
          data: COUNTRY_KEYS.map(k => MACRO.buffett[k].ratio),
          backgroundColor: COUNTRY_KEYS.map(k => MACRO.buffett[k].ratio >= 150 ? COLOR_UP : (MACRO.buffett[k].ratio >= 115 ? '#f59e0b' : COLOR_DOWN))
        }},
        {{
          label: '150% 歷史高估警戒線',
          data: COUNTRY_KEYS.map(() => 150),
          type: 'line',
          borderColor: '#1e293b',
          borderDash: [5, 5],
          borderWidth: 1.5,
          pointRadius: 0
        }}
      ]
    }},
    options: {{ responsive: true }}
  }});

  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{
      labels: COUNTRY_KEYS.map(k => MODELS.countries[k].name.split(' ')[0]),
      datasets: [{{
        label: '相對於美元之匯率高估(+) / 低估(-) 百分比 (%)',
        data: COUNTRY_KEYS.map(k => MACRO.big_mac[k].usd_raw),
        backgroundColor: COUNTRY_KEYS.map(k => twColor(MACRO.big_mac[k].usd_raw))
      }}]
    }},
    options: {{ responsive: true }}
  }});
}}

function renderDailyLiveView() {{
  const selDailyK = selectedCountryKey || 'Taiwan_TAIEX';
  const cur = DAILY.markets[selDailyK] || DAILY.markets['Taiwan_TAIEX'];
  const avgBear = COUNTRY_KEYS.reduce((s, k) => s + DAILY.markets[k].bear_prob_pct, 0) / COUNTRY_KEYS.length;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">${{cur.name}} 最新股市收盤指數 (收盤${{cur.close_cst}})</div><div class="kpi-val">${{cur.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">開盤：${{cur.open.toLocaleString(undefined, {{minimumFractionDigits:2}})}} | 單日：<span class="${{twClass(cur.day_chg_pct)}}">${{fmtSigned(cur.day_chg_pct, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">${{cur.name}} 自動推測目標點位</div><div class="kpi-val">${{cur.target_pt.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">推估報酬：<span class="${{twClass(cur.pred_ret_pct)}}">${{fmtSigned(cur.pred_ret_pct, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">原油 / OVX (美盤05:00收)</div><div class="kpi-val">$${{DAILY.live_wti.toFixed(2)}}</div><div class="kpi-sub">CBOE OVX 恐慌指數：${{DAILY.live_ovx.toFixed(2)}}</div></div>
    <div class="kpi-card"><div class="kpi-title">十大市場平均熊市機率</div><div class="kpi-val" style="color:${{avgBear>=50?COLOR_UP:COLOR_FLAT}}">${{avgBear.toFixed(1)}}%</div><div class="kpi-sub">${{cur.name}} 熊市機率：${{cur.bear_prob_pct.toFixed(1)}}%</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式三：分時段盤後自動推估】最近排程：${{DAILY.update_timestamp}}`;
  document.getElementById('analysisText').innerHTML = `
    <strong>【分時段抓取運作機制】</strong>本系統依據各地交易所實際收盤時間分批自動更新（<strong>台股 13:45、日股 14:45、中股 15:15、港股 16:15、歐股四國 01:15、美加與原油 05:20</strong>），確保各國數據皆為真實收盤後的第一手數值。<br>
    <strong>【最新推論摘要】</strong><b>${{cur.name}}</b> 最新收盤 <b>${{cur.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點，模型自動推測後續目標點位為 <b>${{cur.target_pt.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點（預期報酬 <b class="${{twClass(cur.pred_ret_pct)}}">${{fmtSigned(cur.pred_ret_pct, 2, '%')}}</b>），熊市風險機率 <b>${{cur.bear_prob_pct.toFixed(1)}}%</b>（<b>${{cur.signal}}</b>）。
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "台股、G7 與中港十大市場分時段開收盤與自動推測總表";
  document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>台灣收盤時點</th><th>當日開盤價</th><th>當日收盤價</th><th>單日漲跌</th><th>推測目標點位</th><th>熊市機率</th><th>各國獨立更新時間紀錄</th></tr>`;
  document.getElementById('tableBody').innerHTML = COUNTRY_KEYS.map(k => {{
    const m = DAILY.markets[k];
    return `<tr class="${{k===selDailyK?'highlight-tw':''}}">
      <td>${{m.name}}</td>
      <td>${{m.close_cst}}</td>
      <td>${{m.open.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td>
      <td><strong>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td class="${{twClass(m.day_chg_pct)}}">${{fmtSigned(m.day_chg_pct, 2, '%')}}</td>
      <td>${{m.target_pt.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td>
      <td><strong>${{m.bear_prob_pct.toFixed(1)}}%</strong></td>
      <td style="font-size:11.5px; color:var(--muted);">${{m.sync_time}}</td>
    </tr>`;
  }}).join('');

  document.getElementById('chart1Title').innerText = `${{cur.name}} 近 60 個交易日開盤價 vs 收盤價走勢`;
  document.getElementById('chart2Title').innerText = "各國最新自動推測熊市風險機率 (%)";

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();

  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{
      labels: DAILY.recent_dates,
      datasets: [
        {{ label: '每日收盤價 (Close)', data: cur.recent_close, borderColor: '#1b365d', backgroundColor: 'rgba(27,54,93,0.1)', borderWidth: 2, fill: true, tension: 0.2 }},
        {{ label: '每日開盤價 (Open)', data: cur.recent_open, borderColor: '#f59e0b', borderDash: [4, 4], borderWidth: 1.6, fill: false, tension: 0.2 }}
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
        backgroundColor: COUNTRY_KEYS.map(k => DAILY.markets[k].bear_prob_pct >= 50 ? COLOR_UP : '#0ea5e9')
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
  const selK = selectedCountryKey || 'Taiwan_TAIEX';
  const curDaily = DAILY.markets[selK] || DAILY.markets['Taiwan_TAIEX'];

  if (currentScope === 'ALL') {{
    const focusR = data.results[selK];
    const focusRetPct = focusR.predRet * 100;
    const avgProb = COUNTRY_KEYS.reduce((acc, k) => acc + data.results[k].bearProb, 0) / COUNTRY_KEYS.length;
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">${{curDaily.name}} 最新股市收盤指數</div><div class="kpi-val">${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{curDaily.latest_date}} | 單日：<span class="${{twClass(curDaily.day_chg_pct)}}">${{fmtSigned(curDaily.day_chg_pct, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">${{focusR.name}} 預測目標點位</div><div class="kpi-val">${{focusR.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:2}})}}</div><div class="kpi-sub">預期報酬：<span class="${{twClass(focusRetPct)}}">${{fmtSigned(focusRetPct, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">${{focusR.name}} 熊市預警機率</div><div class="kpi-val">${{(focusR.bearProb*100).toFixed(1)}}%</div><div class="kpi-sub"><span class="badge ${{focusR.badgeClass}}">${{focusR.signal}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">十大市場平均熊市風險</div><div class="kpi-val">${{(avgProb*100).toFixed(1)}}%</div><div class="kpi-sub">自訂情境模擬</div></div>
    `;
    document.getElementById('analysisTitle').innerText = `模式二：全市場自訂情境量化預測研判（焦點：${{focusR.name}}）`;
    document.getElementById('analysisText').innerHTML = `焦點市場 <b>${{curDaily.name}}</b> 最新收盤指數 <b>${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點；在台股輸入 <b>${{data.inTaiex.toLocaleString()}}</b> 點、WTI 原油 <b>$${{data.inWti.toFixed(2)}}</b>、OVX <b>${{data.inOvx.toFixed(2)}}</b> 情境下，<b>${{focusR.name}}</b> 預測目標點位為 <b>${{focusR.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:2}})}}</b> 點，十大市場平均熊市機率為 <b>${{(avgProb*100).toFixed(1)}}%</b>。`;
    document.getElementById('allCountriesTableCard').classList.remove('hidden');
    document.getElementById('tableTitle').innerText = "台股、G7 與中港十大市場自訂情境預測總表";
    document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>最新收盤指數</th><th>預測下期報酬</th><th>預測目標點位</th><th>1倍標準差區間</th><th>熊市機率</th><th>多空走向研判</th></tr>`;
    document.getElementById('tableBody').innerHTML = COUNTRY_KEYS.map(k => {{
      const r = data.results[k];
      const liveC = DAILY.markets[k].close;
      const rPct = r.predRet * 100;
      return `<tr class="${{k===selK?'highlight-tw':''}}"><td>${{r.name}}</td><td><strong>${{liveC.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td><td class="${{twClass(rPct)}}">${{fmtSigned(rPct, 2, '%')}}</td><td>${{r.targetIdx.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td><td>${{r.lowBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}} ~ ${{r.highBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}}</td><td><strong>${{(r.bearProb*100).toFixed(1)}}%</strong></td><td><span class="badge ${{r.badgeClass}}">${{r.signal}}</span></td></tr>`;
    }}).join('');
    renderSimpleCharts(COUNTRY_KEYS.map(k => data.results[k].name.split(' ')[0]), COUNTRY_KEYS.map(k => +(data.results[k].bearProb * 100).toFixed(1)), COUNTRY_KEYS.map(k => +(data.results[k].predRet * 100).toFixed(2)), "跨國熊市預警機率 (%)", "跨國預期報酬率 (%) [漲紅／跌綠]", "bar");
  }} else {{
    const r = data.results[selK];
    const rPct = r.predRet * 100;
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">${{curDaily.name}} 最新股市收盤指數</div><div class="kpi-val">${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{curDaily.latest_date}} | 單日：<span class="${{twClass(curDaily.day_chg_pct)}}">${{fmtSigned(curDaily.day_chg_pct, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">預測目標點位</div><div class="kpi-val">${{r.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:2}})}}</div><div class="kpi-sub">預期報酬：<span class="${{twClass(rPct)}}">${{fmtSigned(rPct, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">技術性熊市機率</div><div class="kpi-val">${{(r.bearProb*100).toFixed(1)}}%</div><div class="kpi-sub"><span class="badge ${{r.badgeClass}}">${{r.signal}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">波動區間</div><div class="kpi-val" style="font-size:19px;">${{r.lowBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}} ~ ${{r.highBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}}</div><div class="kpi-sub">年化報酬：<span class="${{twClass(r.cagr*100)}}">${{fmtSigned(r.cagr*100, 2, '%')}}</span> | 最大回撤：<span class="${{twClass(r.mdd*100)}}">${{fmtSigned(r.mdd*100, 2, '%')}}</span></div></div>
    `;
    document.getElementById('analysisTitle').innerText = `模式一：【單一市場深度預測】${{r.name}}`;
    document.getElementById('analysisText').innerHTML = `針對 <b>${{r.name}}</b>，最新股市收盤指數為 <b>${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點（${{curDaily.latest_date}}），模型預估報酬率 <b class="${{twClass(rPct)}}">${{fmtSigned(rPct, 2, '%')}}</b>，目標點位 <b>${{r.targetIdx.toLocaleString(undefined, {{maximumFractionDigits:2}})}}</b> 點，熊市機率 <b>${{(r.bearProb*100).toFixed(1)}}%</b>。`;
    document.getElementById('allCountriesTableCard').classList.add('hidden');
    const histKey = HISTORY.close[selK] ? selK : 'Taiwan_TAIEX';
    renderSimpleCharts(HISTORY.dates.slice(-36), HISTORY.close[histKey].slice(-36), HISTORY.dd12[histKey].slice(-36), `${{r.name}} 近三年收盤走勢`, `${{r.name}} 近三年 12M 回撤 (%) [漲紅／跌綠]`, "line");
  }}
}}

function renderHistoryView() {{
  const y = document.getElementById('selYear').value; const m = document.getElementById('selMonth').value;
  const targetDate = `${{y}}-${{m}}`; const idx = HISTORY.dates.indexOf(targetDate);
  if (idx === -1) return;
  const wtiVal = HISTORY.wti[idx]; const rvVal = HISTORY.wti_rv[idx]; const ovxVal = HISTORY.ovx[idx] >= 0 ? HISTORY.ovx[idx].toFixed(2) : "尚未發布";
  const kpiDiv = document.getElementById('kpiContainer');
  const selK = selectedCountryKey || 'Taiwan_TAIEX';
  const curDaily = DAILY.markets[selK] || DAILY.markets['Taiwan_TAIEX'];
  const mName = MODELS.countries[selK].name;
  const histK = HISTORY.close[selK] ? selK : 'Taiwan_TAIEX';
  const histKeys = Object.keys(HISTORY.close);

  if (currentScope === 'ALL') {{
    const focusClose = HISTORY.close[histK][idx]; const focusRet = HISTORY.ret[histK][idx];
    const bearCount = histKeys.filter(k => HISTORY.dd12[k][idx] <= -20).length;
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">${{curDaily.name}} 最新股市收盤指數</div><div class="kpi-val">${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{curDaily.latest_date}} | 單日：<span class="${{twClass(curDaily.day_chg_pct)}}">${{fmtSigned(curDaily.day_chg_pct, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">${{mName}} (${{targetDate}} 月底收盤)</div><div class="kpi-val">${{focusClose.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">該月報酬：<span class="${{twClass(focusRet)}}">${{fmtSigned(focusRet, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">原油波動率 / OVX (${{targetDate}})</div><div class="kpi-val">${{rvVal.toFixed(1)}}%</div><div class="kpi-sub">WTI：$${{wtiVal.toFixed(2)}} | OVX：${{ovxVal}}</div></div>
      <div class="kpi-card"><div class="kpi-title">熊市國家數 (${{targetDate}})</div><div class="kpi-val">${{bearCount}} / ${{histKeys.length}} 國</div><div class="kpi-sub">12M回撤 ≤ -20%</div></div>
    `;
    document.getElementById('analysisTitle').innerText = `【歷史回溯】${{targetDate}} 全球股市狀態（焦點：${{mName}}）`;
    document.getElementById('analysisText').innerHTML = `<b>${{mName}}</b> 最新股市收盤指數為 <b>${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點；回溯 <b>${{targetDate}}</b> 月底收盤為 <b>${{focusClose.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點（單月 <b class="${{twClass(focusRet)}}">${{fmtSigned(focusRet, 2, '%')}}</b>），當時 WTI 原油為 <b>$${{wtiVal.toFixed(2)}}</b> 美元（OVX：<b>${{ovxVal}}</b>），全球共有 <b>${{bearCount}}</b> 個市場陷入週期性技術熊市。`;
    document.getElementById('allCountriesTableCard').classList.remove('hidden');
    document.getElementById('tableTitle').innerText = `${{targetDate}} 歷史實證總表`;
    document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>最新收盤指數</th><th>${{targetDate}} 收盤指數</th><th>單月報酬</th><th>12M回撤</th><th>歷史高點回撤</th><th>狀態判定</th></tr>`;
    document.getElementById('tableBody').innerHTML = histKeys.map(k => {{
      const liveC = DAILY.markets[k].close;
      const cVal = HISTORY.close[k][idx]; const rVal = HISTORY.ret[k][idx]; const dd12 = HISTORY.dd12[k][idx]; const ddCum = HISTORY.dd_cum[k][idx]; const isBear = dd12 <= -20;
      return `<tr class="${{k===selK?'highlight-tw':''}}"><td>${{MODELS.countries[k].name}}</td><td><strong>${{liveC.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td><td>${{cVal.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td><td class="${{twClass(rVal)}}">${{fmtSigned(rVal, 2, '%')}}</td><td class="${{twClass(dd12)}}">${{fmtSigned(dd12, 2, '%')}}</td><td class="${{twClass(ddCum)}}">${{fmtSigned(ddCum, 2, '%')}}</td><td><span class="badge ${{isBear?'badge-danger':'badge-success'}}">${{isBear?'技術性熊市':'非熊市區間'}}</span></td></tr>`;
    }}).join('');
    renderSimpleCharts(histKeys.map(k => MODELS.countries[k].name.split(' ')[0]), histKeys.map(k => HISTORY.dd12[k][idx]), histKeys.map(k => HISTORY.ret[k][idx]), `${{targetDate}} 12M 回撤 (%) [漲紅／跌綠]`, `${{targetDate}} 單月報酬 (%) [漲紅／跌綠]`, "bar");
  }} else {{
    const cVal = HISTORY.close[histK][idx]; const rVal = HISTORY.ret[histK][idx]; const dd12 = HISTORY.dd12[histK][idx]; const ddCum = HISTORY.dd_cum[histK][idx];
    kpiDiv.innerHTML = `
      <div class="kpi-card"><div class="kpi-title">${{curDaily.name}} 最新股市收盤指數</div><div class="kpi-val">${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{curDaily.latest_date}} | 單日：<span class="${{twClass(curDaily.day_chg_pct)}}">${{fmtSigned(curDaily.day_chg_pct, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">${{mName}} (${{targetDate}} 月底收盤)</div><div class="kpi-val">${{cVal.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">單月：<span class="${{twClass(rVal)}}">${{fmtSigned(rVal, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">12M 回撤 (${{targetDate}})</div><div class="kpi-val" style="color:${{twColor(dd12)}}">${{fmtSigned(dd12, 2, '%')}}</div><div class="kpi-sub">${{dd12<=-20?'週期性熊市':'正常區間'}} | 歷史高點回撤：<span class="${{twClass(ddCum)}}">${{fmtSigned(ddCum, 2, '%')}}</span></div></div>
      <div class="kpi-card"><div class="kpi-title">同期油價 (${{targetDate}})</div><div class="kpi-val">$${{wtiVal.toFixed(2)}}</div><div class="kpi-sub">OVX：${{ovxVal}}</div></div>
    `;
    document.getElementById('analysisTitle').innerText = `【單一市場歷史回溯】${{mName}} (${{targetDate}})`;
    document.getElementById('analysisText').innerHTML = `<b>${{mName}}</b> 最新股市收盤指數為 <b>${{curDaily.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點（${{curDaily.latest_date}}）；於 <b>${{targetDate}}</b> 月底收盤 <b>${{cVal.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點，單月報酬 <b class="${{twClass(rVal)}}">${{fmtSigned(rVal, 2, '%')}}</b>。`;
    document.getElementById('allCountriesTableCard').classList.add('hidden');
    const sI = Math.max(0, idx - 12); const eI = Math.min(HISTORY.dates.length, idx + 13);
    renderSimpleCharts(HISTORY.dates.slice(sI, eI), HISTORY.close[histK].slice(sI, eI), HISTORY.dd12[histK].slice(sI, eI), `${{mName}} 前後一年走勢`, `${{mName}} 前後一年回撤 (%) [漲紅／跌綠]`, "line");
  }}
}}

function renderSimpleCharts(labels, data1, data2, title1, title2, type) {{
  document.getElementById('chart1Title').innerText = title1;
  document.getElementById('chart2Title').innerText = title2;
  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: type,
    data: {{
      labels: labels,
      datasets: [{{
        label: title1,
        data: data1,
        backgroundColor: type === 'bar' ? data1.map(v => twColor(v)) : 'rgba(27,54,93,0.12)',
        borderColor: '#1b365d',
        borderWidth: 2,
        fill: type === 'line',
        tension: 0.25
      }}]
    }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: type,
    data: {{
      labels: labels,
      datasets: [{{
        label: title2,
        data: data2,
        backgroundColor: type === 'bar' ? data2.map(v => twColor(v)) : 'rgba(14,165,233,0.15)',
        borderColor: '#0ea5e9',
        borderWidth: 2,
        fill: type === 'line',
        tension: 0.25
      }}]
    }},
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
