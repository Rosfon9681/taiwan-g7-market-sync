from datetime import datetime, timedelta, timezone
import json
import os
import re
import sys
import urllib.request
import warnings
from zoneinfo import ZoneInfo

import numpy as np
from openpyxl.utils import get_column_letter
import pandas as pd
from sklearn.linear_model import LogisticRegression, Ridge
from sklearn.preprocessing import StandardScaler
import yfinance as yf

warnings.filterwarnings("ignore")

base_dir = os.path.dirname(os.path.abspath(__file__))
file_g7 = os.path.join(base_dir, "Taiwan_G7_Analysis_1999_2026.xlsx")
file_oil = os.path.join(base_dir, "分析石油波動性預測台股_G7熊市.xlsx")
daily_excel_path = os.path.join(base_dir, "台股與G7每日開盤收盤資料庫.xlsx")
state_json_path = os.path.join(base_dir, "market_sync_timestamps.json")
layout_state_path = os.path.join(base_dir, "layout_release_state.json")
output_html = os.path.join(base_dir, "台股與G7量化預測與歷史回測互動網頁.html")

if not os.path.exists(file_g7) or not os.path.exists(file_oil):
  raise FileNotFoundError(
      "找不到基礎月頻 Excel 檔案，請確認兩份 Excel 皆在 CMD板股市資料 資料夾內！"
  )

LAYOUT_VERSION = "2026.12.01-v17-twse-tpex-fast-lookup"
LAYOUT_CHANGELOG = [
    "整合 TWSE／TPEx 官方即時行情與 .TW／.TWO 自動比對，解決個股查無報價與 2303 誤跳 2330 的問題",
    "加入平行競速抓取與逾時保護、快取加速，並同步呈現 PE、PB、殖利率與反推 EPS",
    "鎖定排程啟動的台灣時間（Asia/Taipei / UTC+8）寫入時間戳記，並保留完整八大分析模式與公開版同步",
]

SECTOR_LABELS = [
    "科技／AI／半導體",
    "金融／保險／高息",
    "能源／原物料／工業",
    "消費／醫藥／內需",
    "公用事業／防禦",
]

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
        "cycle_phase": "擴張後期／科技驅動成長",
        "cycle_profile": (
            "出口與 AI 供應鏈拉貨動能強勁，企業獲利維持高檔，但盤面高度集中於半導體與"
            "伺服器族群，指數波動度相對高於防禦型市場。"
        ),
        "cycle_future": (
            "短期仍受惠於算力與高階晶片需求支撐，惟須留意基期墊高後的震盪加劇與外資"
            "資金節奏調整。"
        ),
        "ai_trend_note": (
            "AI 算力與先進封裝需求仍為核心主軸，中長線具技術護城河，短線則易隨美股科技"
            "與量能出現高檔震盪。"
        ),
        "ai_recommendation": (
            "偏重核心科技權值與高階供應鏈波段操作，並搭配部分高息或防禦部位控管回檔風險。"
        ),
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
        "cycle_phase": "溫和擴張／獲利韌性階段",
        "cycle_profile": (
            "就業與消費仍具韌性，大型科技與雲端軟體獲利貢獻顯著，金融與工業板塊受惠於"
            "企業投資與資本市場活動。"
        ),
        "cycle_future": (
            "後續走勢取決於通膨與利率路徑、企業財報廣度是否由少數巨頭擴散至中大型股，"
            "以及估值消化速度。"
        ),
        "ai_trend_note": (
            "雲端平台、AI 應用變現與企業軟體仍是全球商業模式演進核心，但高估值板塊對"
            "利率與財報預期較敏感。"
        ),
        "ai_recommendation": (
            "適合採核心配置分批布局，兼顧大型科技與金融／醫療等均衡板塊以分散單一估值風險。"
        ),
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
        "cycle_phase": "結構轉型／溫和復甦擴張",
        "cycle_profile": (
            "擺脫長年通縮陰霾後，薪資與企業治理改革持續推進，半導體設備與工業製造具備"
            "全球供應鏈地位。"
        ),
        "cycle_future": (
            "未來需密切留意日圓匯率變化與央行政策調整節奏，匯率回升可能帶來短線出口股"
            "獲利了結壓力。"
        ),
        "ai_trend_note": (
            "半導體前段製程設備、材料與精密自動化在 AI 供應鏈中具關鍵角色，隨全球晶圓廠"
            "擴產維持中長期題材。"
        ),
        "ai_recommendation": (
            "可作為亞太多元配置的一環，留意日圓匯率波動並以設備／治理改革題材為主。"
        ),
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
        "cycle_phase": "低速成長／防禦與配息支撐",
        "cycle_profile": (
            "經濟增速溫和，但指數成分股高度集中於能源、礦業、銀行與製藥等現金流穩健、股息"
            "率較高的傳統龍頭。"
        ),
        "cycle_future": (
            "未來趨勢與大宗商品價格、全球利率與跨國營收匯兌相關，較適合作為收益與防禦"
            "配置而非高成長衝刺。"
        ),
        "ai_trend_note": (
            "直接 AI 權重較低，主要透過企業營運效率、金融風控與醫藥研發輔助間接受益。"
        ),
        "ai_recommendation": (
            "適合定位為低波動、重配息的防禦型資產，與高成長科技市場互補配置。"
        ),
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
        "cycle_phase": "築底修復／工業與政策催化",
        "cycle_profile": (
            "實體製造與外貿仍受外部與能源成本牽動，但企業軟體、工業自動化與金融龍頭展現"
            "一定韌性。"
        ),
        "cycle_future": (
            "未來能否加速回升，關鍵在於歐元區內需、國防基建支出落地與全球工業訂單回溫。"
        ),
        "ai_trend_note": (
            "工業 AI、智慧製造與企業軟體整合是主要方向，在製造現場應用具實質落地場景。"
        ),
        "ai_recommendation": (
            "適合在估值偏低或歐洲政策催化階段分批關注工業與軟體龍頭，控制部位規模。"
        ),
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
        "cycle_phase": "震盪整固／消費與航太分化",
        "cycle_profile": (
            "精品與非必需消費受全球高階消費力道起伏影響，航太與電機基建則受惠於長約訂單"
            "支撐。"
        ),
        "cycle_future": (
            "後續觀察重點為全球奢侈品需求是否重拾成長動能，以及財政與利率環境對企業投資"
            "的影響。"
        ),
        "ai_trend_note": (
            "偏重品牌數位化、供應鏈排程與工業工程應用，非純硬體算力主導市場。"
        ),
        "ai_recommendation": (
            "適合搭配全球消費與工業景氣循環觀察，不宜單押單一高景氣循環品牌。"
        ),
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
        "cycle_phase": "商品週期連動／穩健息收",
        "cycle_profile": (
            "經濟與股市高度連動能源、礦業與北美金融體系，具備較佳的股息回饋與原物料抗通膨"
            "特性。"
        ),
        "cycle_future": (
            "未來走勢主要隨油價、金屬價格與北美利率／貿易政策起伏，適合在通膨或商品上行"
            "情境發揮配置價值。"
        ),
        "ai_trend_note": (
            "主要應用於資源探勘最佳化、工業營運與金融服務，純科技權重占比相對較低。"
        ),
        "ai_recommendation": (
            "可作為原物料與金融息收補充部位，與科技成長型市場形成低相關搭配。"
        ),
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
        "cycle_phase": "金融與基建支撐／景氣溫和",
        "cycle_profile": (
            "銀行保險與能源公用事業構成指數核心，受惠於股東配息與歐洲能源轉型投資，但"
            "整體成長彈性依賴歐元區景氣。"
        ),
        "cycle_future": (
            "後續須留意歐洲央行利率調整對銀行利差的影響，以及歐元區製造與投資動能。"
        ),
        "ai_trend_note": (
            "科技權重較低，以金融數位化與能源電網管理應用為主。"
        ),
        "ai_recommendation": (
            "適合以高息與金融估值題材角度看待，控制單一市場曝險比例。"
        ),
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
        "cycle_phase": "政策托底與結構轉型期",
        "cycle_profile": (
            "傳統地產與部分內需仍在調整消化，但政策支持的高端製造、科技自主與高股息金融"
            "板塊呈現結構分化。"
        ),
        "cycle_future": (
            "未來趨勢高度依賴宏觀刺激政策力度、消費信心回溫與企業盈利能否全面改善。"
        ),
        "ai_trend_note": (
            "AI 算力、國產替代與智慧製造獲得高度政策關注，具備題材與政策催化，但需驗證"
            "商業變現與獲利兌現進度。"
        ),
        "ai_recommendation": (
            "建議採分批布局與政策題材波段策略，並留意內需數據與市場量能變化。"
        ),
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
        "cycle_phase": "流動性與估值修復震盪期",
        "cycle_profile": (
            "兼具離岸金融、高息公用事業與大型網路科技權值，估值水準相對具彈性，但對"
            "外資流向與利率環境敏感。"
        ),
        "cycle_future": (
            "未來表現取決於南向與外資資金動能、大型科技與金融企業獲利及回購支撐力度。"
        ),
        "ai_trend_note": (
            "大型網路平台與 AI 應用在港股科技權值中占重要位置，資金回流時反彈彈性大，"
            "但波動幅度亦高。"
        ),
        "ai_recommendation": (
            "適合搭配資金動能與估值水位逢回分批操作，避免在情緒過熱時追高。"
        ),
    },
}

EXTRA_CORR_CONFIG = {
    "Korea_KOSPI": {
        "sym": "^KS11",
        "name": "南韓KOSPI (KOSPI)",
        "group": "EXTRA",
        "close_cst": "14:30",
        "corr_ref": "與台股 TAIEX／美股科技關聯度高",
        "corr_est": 0.78,
        "favored_bull": "記憶體與半導體、電池與電動車供應鏈、大型製造",
        "favored_bear": "電信、防禦型內需與高息金融",
        "reason_bull": (
            "與台股同屬亞洲半導體與電子硬體供應鏈核心，記憶體與 AI 伺服器零組件需求回溫時連動性強。"
        ),
        "reason_bear": "外資進出與半導體景氣循環波動大，轉弱時資金偏向防禦與內需。",
        "sector_weights_bull": [44, 18, 18, 12, 8],
        "sector_weights_bear": [15, 16, 16, 27, 26],
        "sector_share": [42, 16, 22, 12, 8],
        "core_sectors": ["科技／AI／半導體", "能源／原物料／工業"],
        "outlook": (
            "南韓 KOSPI 與台股、美股科技鏈高度連動，記憶體與出口動能是核心觀察指標，另須留意企業價值提升計畫推進與外資動向。"
        ),
        "strengths": "記憶體晶片與硬體製造規模大，與台美科技循環連動度高。",
        "weaknesses": "財閥權值集中、外資流向與景氣循環起伏較大。",
        "cycle_phase": "出口與科技循環連動期",
        "cycle_profile": (
            "半導體出口與全球科技資本支出高度相關，呈現典型景氣循環與外資敏感度高特徵。"
        ),
        "cycle_future": "後續走勢緊扣全球記憶體報價、AI 伺服器需求與外資買賣超節奏。",
        "ai_trend_note": (
            "高頻寬記憶體（HBM）與先進製程材料為核心亮點，與台股半導體具高度互補與連動。"
        ),
        "ai_recommendation": "可作為科技供應鏈延伸比較標的，留意外資與記憶體報價波動。",
    },
    "India_SENSEX": {
        "sym": "^BSESN",
        "name": "印度SENSEX (SENSEX)",
        "group": "EXTRA",
        "close_cst": "18:00",
        "corr_ref": "與全球成長與美股風險偏好關聯度高",
        "corr_est": 0.62,
        "favored_bull": "大型銀行金融、IT 服務、工業基建與內需消費",
        "favored_bear": "必需性消費、醫藥與防禦型權值",
        "reason_bull": "受惠於內需成長、數位基建與金融深化，全球風險偏好佳時吸引長線成長資金。",
        "reason_bear": "估值水準相對不低，全球風險趨避或利率壓力升高時易出現獲利了結。",
        "sector_weights_bull": [24, 34, 18, 16, 8],
        "sector_weights_bear": [14, 20, 14, 28, 24],
        "sector_share": [18, 36, 20, 18, 8],
        "core_sectors": ["金融／保險／高息", "消費／醫藥／內需"],
        "outlook": (
            "印度 SENSEX 以金融、IT 服務與內需工業為主，中長期成長動能受人口與內需支撐，但估值與外資資金節奏需持續追蹤。"
        ),
        "strengths": "內需成長動能與金融板塊權重高，中長期結構成長題材明確。",
        "weaknesses": "估值相對偏高，對外資流動性與全球風險情緒敏感。",
        "cycle_phase": "內需與金融擴張期",
        "cycle_profile": "信貸擴張、基建與內需消費支撐企業獲利，金融股在指數中具主導地位。",
        "cycle_future": "未來趨勢取決於企業獲利成長能否匹配估值、通膨與利率環境及外資動向。",
        "ai_trend_note": "以軟體服務、數位轉型與企業應用為主，硬體半導體比重低於台韓。",
        "ai_recommendation": "適合以中長期內需成長視角比較，拉回時分批關注較佳。",
    },
    "Australia_ASX200": {
        "sym": "^AXJO",
        "name": "澳洲ASX200 (ASX 200)",
        "group": "EXTRA",
        "close_cst": "14:00",
        "corr_ref": "與加股 TSX／英股 FTSE／中港商品需求關聯度高",
        "corr_est": 0.71,
        "favored_bull": "礦業與原物料、能源與大型銀行",
        "favored_bear": "醫療保健、必需消費與高息防禦",
        "reason_bull": (
            "與加拿大 TSX、英國富時 100 類似，礦業、原物料與大型銀行權重高，受惠商品與息收題材。"
        ),
        "reason_bear": "全球商品需求放緩或利率高檔時，成長動能較溫和。",
        "sector_weights_bull": [12, 34, 32, 12, 10],
        "sector_weights_bear": [10, 22, 16, 27, 25],
        "sector_share": [8, 34, 28, 18, 12],
        "core_sectors": ["金融／保險／高息", "能源／原物料／工業"],
        "outlook": (
            "澳洲 ASX 200 高度集中於銀行與礦業原物料，股息率具一定支撐，適合與加股、英股及中港原物料需求連動觀察。"
        ),
        "strengths": "銀行與礦業龍頭穩健、股息殖利率具吸引力，商品連動度高。",
        "weaknesses": "科技權重低，成長爆發力相對溫和且受原物料價格影響大。",
        "cycle_phase": "商品與金融息收震盪期",
        "cycle_profile": "銀行與礦業構成主要權重，兼具息收與原物料循環特性。",
        "cycle_future": "後續觀察鐵礦砂／能源價格、亞洲需求與國內通膨利率路徑。",
        "ai_trend_note": "直接科技權重較低，偏向企業營運與資源管理應用。",
        "ai_recommendation": "適合與加股、英股做跨國原物料與高息配置比較。",
    },
    "Switzerland_SMI": {
        "sym": "^SSMI",
        "name": "瑞士SMI (SMI)",
        "group": "EXTRA",
        "close_cst": "00:30",
        "corr_ref": "與歐股（德法瑞）／美股防禦板塊關聯度高",
        "corr_est": 0.69,
        "favored_bull": "醫藥保健、全球品牌消費與金融保險",
        "favored_bear": "製藥醫療、必需消費與防禦型龍頭",
        "reason_bull": "擁有全球大型製藥與民生消費龍頭，在景氣穩健或防禦需求升溫時具穩健度。",
        "reason_bear": "防禦屬性鮮明，市場震盪時相對抗跌，但純多頭衝刺階段漲幅通常較溫和。",
        "sector_weights_bull": [14, 24, 14, 36, 12],
        "sector_weights_bear": [12, 20, 12, 40, 16],
        "sector_share": [10, 22, 14, 42, 12],
        "core_sectors": ["消費／醫藥／內需", "金融／保險／高息"],
        "outlook": (
            "瑞士 SMI 以製藥保健與全球消費龍頭為主，防禦與品質因子突出，適合與歐美市場進行防禦度對比。"
        ),
        "strengths": "製藥與全球品牌護城河深，防禦性與現金流品質佳。",
        "weaknesses": "成分股集中度高，科技成長權重相對較少。",
        "cycle_phase": "防禦與品質穩健期",
        "cycle_profile": "醫藥與消費龍頭占比高，受單一景氣循環衝擊相對溫和。",
        "cycle_future": "未來觀察新藥研發／產品定價、瑞郎匯率與全球防禦配置需求。",
        "ai_trend_note": "主要應用於生技醫藥研發與企業營運效率提升。",
        "ai_recommendation": "可作為高波動成長市場的防禦與品質對比標的。",
    },
}

ALL_MARKETS = {**MARKET_CONFIG, **EXTRA_CORR_CONFIG}

COMMODITY_CONFIG = {
    "WTI_Crude": {"sym": "CL=F", "group": "US"},
    "CBOE_OVX": {"sym": "^OVX", "group": "US"},
}

OFFICIAL_EXCHANGE_SOURCES = {
    "Taiwan_TAIEX": ["https://taiwanindex.com.tw/en/indexes/board/twse"],
    "Japan_Nikkei225": [
        "https://quote.jpx.co.jp/jpxhp/main/index.aspx?F=e_real_index&qcode=101"
    ],
    "UK_FTSE100": ["https://www.londonstockexchange.com/en/indices/ftse-100"],
    "Germany_DAX": ["https://live.deutsche-boerse.com/indices/dax"],
    "France_CAC40": [
        "https://live.euronext.com/en/product/indices/FR0003500008-XPAR"
    ],
    "Italy_FTSEMIB": [
        "https://www.borsaitaliana.it/borsa/indici/indici-in-continua/dettaglio.html?indexCode=FTSEMIB&lang=en"
    ],
    "US_SP500": ["https://www.spglobal.com/spdji/en/indices/equity/sp-500/"],
    "Canada_TSX": ["https://www.tsx.com/en/markets/equities/indices"],
    "China_CSI300": [
        "https://www.csindex.com.cn/#/indices/family/detail?indexCode=000300"
    ],
    "HK_HSI": ["https://www.hsi.com.hk/eng/indexes/all-indexes/hsi"],
}


def fetch_official_index_value(key):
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
          r"FTSE\s*100[^0-9]{0,60}(1[0-9],[0-9]{3}\.[0-9]{2}|[789],[0-9]{3}\.[0-9]{2})"
      ],
      "Germany_DAX": [r"DAX[^0-9]{0,60}([123][0-9],[0-9]{3}\.[0-9]{2})"],
      "France_CAC40": [r"CAC\s*40[^0-9]{0,60}([6789],[0-9]{3}\.[0-9]{2})"],
      "Italy_FTSEMIB": [
          r"FTSE\s*MIB[^0-9]{0,60}([3456][0-9],[0-9]{3}\.[0-9]{2}|[3456][0-9]{4}\.[0-9]{2})"
      ],
      "US_SP500": [
          r"S&amp;P\s*500[^0-9]{0,60}([5678],[0-9]{3}\.[0-9]{2})",
      ],
      "Canada_TSX": [
          r"S&amp;P/TSX[^0-9]{0,60}([234][0-9],[0-9]{3}\.[0-9]{2})",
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
      with urllib.request.urlopen(req, timeout=8) as resp:
        raw_html = resp.read().decode("utf-8", errors="ignore")
      clean_text = " ".join(re.sub(r"<[^>]+>", " ", raw_html).split())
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
extra_countries = list(EXTRA_CORR_CONFIG.keys())
all_market_keys = countries + extra_countries

target_group = sys.argv[1].upper() if len(sys.argv) > 1 else "ALL"
tz_tw = ZoneInfo("Asia/Taipei")
now_dt = datetime.now(timezone.utc)
env_cst = os.environ.get("RUN_CST_TIME", "").strip()
if env_cst:
  now_str = env_cst
  try:
    now_tw_dt = datetime.strptime(env_cst, "%Y-%m-%d %H:%M:%S").replace(
        tzinfo=tz_tw
    )
  except ValueError:
    now_tw_dt = datetime.now(tz_tw)
else:
  now_tw_dt = datetime.now(tz_tw)
  now_str = now_tw_dt.strftime("%Y-%m-%d %H:%M:%S")

build_token = now_tw_dt.strftime("%Y%m%d%H%M%S")

print(
    f"[{now_str} CST] 啟動分時段盤後自動更新任務 | 目標區域群組：{target_group}"
)

if os.path.exists(layout_state_path):
  try:
    with open(layout_state_path, "r", encoding="utf-8") as f:
      layout_state = json.load(f)
  except Exception:
    layout_state = {}
else:
  layout_state = {}

prev_ver = layout_state.get("tracked_version")
if prev_ver != LAYOUT_VERSION:
  layout_state["tracked_version"] = LAYOUT_VERSION
  layout_state["pending_since_epoch"] = now_dt.timestamp()
  layout_state["pending_since_str"] = now_str
  layout_state["user_decision"] = "pending"
  layout_state["confirmed_at"] = None

pending_since_epoch = float(
    layout_state.get("pending_since_epoch", now_dt.timestamp())
)
elapsed_sec = max(0.0, now_dt.timestamp() - pending_since_epoch)
user_decision = layout_state.get("user_decision", "pending")

if user_decision == "confirmed":
  push_public_layout = True
  layout_status_label = "已確認（立即推送公開頁）"
elif user_decision == "cancelled":
  push_public_layout = False
  layout_status_label = "已取消推送至公開頁（排程仍更新最新資料）"
else:
  if elapsed_sec >= 600:
    push_public_layout = True
    layout_status_label = "逾 10 分鐘未確認，已自動推送公開版"
  else:
    push_public_layout = False
    remain_sec = int(600 - elapsed_sec)
    layout_status_label = (
        f"待確認中（剩餘約 {remain_sec // 60} 分 {remain_sec % 60} 秒未確認將自動推送）"
    )

layout_state["last_data_sync_at"] = now_str
layout_state["push_public_layout"] = push_public_layout
layout_state["layout_status_label"] = layout_status_label
layout_state["changelog"] = LAYOUT_CHANGELOG
with open(layout_state_path, "w", encoding="utf-8") as f:
  json.dump(layout_state, f, ensure_ascii=False, indent=2)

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
      for k in all_market_keys + list(COMMODITY_CONFIG.keys())
  }

symbols_to_fetch = {}
for k, info in ALL_MARKETS.items():
  if target_group in ["ALL", info["group"]] or (
      target_group != "ALL" and info["group"] == "EXTRA"
  ):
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
    if c_s.empty:
      continue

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
      official_val = fetch_official_index_value(key)
      if official_val is not None:
        target_dt = (
            now_tw_dt.strftime("%Y-%m-%d")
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


def safe_series_tail(df, col):
  if df.empty or col not in df.columns:
    return pd.Series(dtype=float)
  return df[col].dropna()


def fetch_macro_and_valuation_data(daily_close_df):
  gdp_latest = {
      "Taiwan_TAIEX": {"latest_rate": 14.39, "period": "2026 Q3 (主計總處)", "forecast_2026": 13.28, "history": {"2022": 2.68, "2023": 1.12, "2024": 4.59, "2025": 4.85, "2026(F)": 13.28}},
      "US_SP500": {"latest_rate": 2.80, "period": "2026 Q3 年化季增率", "forecast_2026": 2.60, "history": {"2022": 2.51, "2023": 2.89, "2024": 2.80, "2025": 2.45, "2026(F)": 2.60}},
      "Japan_Nikkei225": {"latest_rate": 1.10, "period": "2026 Q3 年化季增率", "forecast_2026": 1.05, "history": {"2022": 0.94, "2023": 1.68, "2024": 0.15, "2025": 1.15, "2026(F)": 1.05}},
      "UK_FTSE100": {"latest_rate": 1.30, "period": "2026 Q3 年增率", "forecast_2026": 1.40, "history": {"2022": 4.84, "2023": 0.34, "2024": 0.95, "2025": 1.35, "2026(F)": 1.40}},
      "Germany_DAX": {"latest_rate": 0.60, "period": "2026 Q3 年增率", "forecast_2026": 0.85, "history": {"2022": 1.37, "2023": -0.31, "2024": -0.20, "2025": 0.55, "2026(F)": 0.85}},
      "France_CAC40": {"latest_rate": 1.20, "period": "2026 Q3 年增率", "forecast_2026": 1.15, "history": {"2022": 2.57, "2023": 0.94, "2024": 1.12, "2025": 1.05, "2026(F)": 1.15}},
      "Canada_TSX": {"latest_rate": 1.85, "period": "2026 Q3 年化季增率", "forecast_2026": 1.90, "history": {"2022": 4.19, "2023": 1.53, "2024": 1.50, "2025": 1.80, "2026(F)": 1.90}},
      "Italy_FTSEMIB": {"latest_rate": 0.80, "period": "2026 Q3 年增率", "forecast_2026": 0.85, "history": {"2022": 4.71, "2023": 0.72, "2024": 0.70, "2025": 0.78, "2026(F)": 0.85}},
      "China_CSI300": {"latest_rate": 4.80, "period": "2026 Q3 年增率", "forecast_2026": 4.75, "history": {"2022": 3.00, "2023": 5.20, "2024": 5.00, "2025": 4.90, "2026(F)": 4.75}},
      "HK_HSI": {"latest_rate": 2.90, "period": "2026 Q3 年增率", "forecast_2026": 2.85, "history": {"2022": -3.70, "2023": 3.20, "2024": 2.50, "2025": 2.80, "2026(F)": 2.85}},
      "Korea_KOSPI": {"latest_rate": 2.20, "period": "2026 Q3 年增率", "forecast_2026": 2.35, "history": {"2022": 2.70, "2023": 1.40, "2024": 2.10, "2025": 2.25, "2026(F)": 2.35}},
      "India_SENSEX": {"latest_rate": 6.70, "period": "2026 Q3 年增率", "forecast_2026": 6.80, "history": {"2022": 7.00, "2023": 8.20, "2024": 6.80, "2025": 6.60, "2026(F)": 6.80}},
      "Australia_ASX200": {"latest_rate": 1.60, "period": "2026 Q3 年增率", "forecast_2026": 1.75, "history": {"2022": 3.80, "2023": 2.00, "2024": 1.50, "2025": 1.65, "2026(F)": 1.75}},
      "Switzerland_SMI": {"latest_rate": 1.40, "period": "2026 Q3 年增率", "forecast_2026": 1.45, "history": {"2022": 2.60, "2023": 0.70, "2024": 1.30, "2025": 1.35, "2026(F)": 1.45}},
  }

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
      "Korea_KOSPI": {"dollar_price": 4.10, "usd_raw": -34.1, "date": "2026-07"},
      "India_SENSEX": {"dollar_price": 2.65, "usd_raw": -57.4, "date": "2026-07"},
      "Australia_ASX200": {"dollar_price": 5.30, "usd_raw": -14.8, "date": "2026-07"},
      "Switzerland_SMI": {"dollar_price": 7.85, "usd_raw": 26.2, "date": "2026-07"},
  }

  buffett_map = {}
  for k in all_market_keys:
    s_c = safe_series_tail(daily_close_df, k)
    base_pt = ALL_MARKETS[k].get("buffett_base_pt", 2500.0)
    base_pct = ALL_MARKETS[k].get("buffett_base_pct", 110.0)
    c_close = float(s_c.iloc[-1]) if len(s_c) > 0 else base_pt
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

latest_summary_rows = []
for c in all_market_keys:
  s_o = safe_series_tail(daily_open_df, c)
  s_c = safe_series_tail(daily_close_df, c)
  if s_c.empty:
    continue
  c_open = float(s_o.iloc[-1]) if len(s_o) > 0 else float(s_c.iloc[-1])
  c_close = float(s_c.iloc[-1])
  prev_close = float(s_c.iloc[-2]) if len(s_c) >= 2 else c_open
  c_date = str(s_c.index[-1])
  day_chg_pct = ((c_close - prev_close) / prev_close * 100) if prev_close else 0.0
  intraday_pct = ((c_close - c_open) / c_open * 100) if c_open else 0.0
  latest_summary_rows.append({
      "市場名稱": ALL_MARKETS[c]["name"],
      "當地收盤(台灣時間)": ALL_MARKETS[c]["close_cst"],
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
for c in all_market_keys:
  if c in daily_close_df.columns:
    short_n = ALL_MARKETS[c]["name"].split(" ")[0]
    combined_oc[f"{short_n}_開盤"] = (
        daily_open_df[c].round(2)
        if c in daily_open_df.columns
        else daily_close_df[c].round(2)
    )
    combined_oc[f"{short_n}_收盤"] = daily_close_df[c].round(2)
if "WTI_Crude" in daily_close_df.columns:
  combined_oc["WTI原油_收盤"] = daily_close_df["WTI_Crude"].round(2)
if "CBOE_OVX" in daily_close_df.columns:
  combined_oc["CBOE_OVX_收盤"] = daily_close_df["CBOE_OVX"].round(2)

all_cols_keep = [c for c in all_market_keys if c in daily_close_df.columns] + [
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
    "core_keys": countries,
    "extra_keys": extra_countries,
    "countries": {},
}

for c in all_market_keys:
  info = ALL_MARKETS[c]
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
    reg_coef = [0.02, -0.01, -0.005, -0.005]
    reg_intercept = 0.004
    res_std = 0.045
    clf_coef = [-0.3, 0.25, 0.2, 0.2]
    clf_intercept = -1.2

  s_c_fallback = safe_series_tail(daily_close_df, c)
  fallback_pt = (
      float(s_c_fallback.iloc[-1])
      if len(s_c_fallback) > 0
      else info.get("buffett_base_pt", 2500.0)
  )

  model_params["countries"][c] = {
      "name": info["name"],
      "is_extra": c in EXTRA_CORR_CONFIG,
      "corr_ref": info.get("corr_ref", "核心市場"),
      "corr_est": info.get("corr_est", 1.0),
      "latest_close": (
          float(close_df[c].iloc[-1]) if c in close_df.columns else fallback_pt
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
          else info.get("corr_est", 0.65)
      ),
      "sector_share": info["sector_share"],
      "core_sectors": info["core_sectors"],
      "outlook": info["outlook"],
      "strengths": info["strengths"],
      "weaknesses": info["weaknesses"],
      "cycle_phase": info["cycle_phase"],
      "cycle_profile": info["cycle_profile"],
      "cycle_future": info["cycle_future"],
      "ai_trend_note": info["ai_trend_note"],
      "ai_recommendation": info["ai_recommendation"],
      "reg_coef": reg_coef,
      "reg_intercept": reg_intercept,
      "res_std": res_std,
      "clf_coef": clf_coef,
      "clf_intercept": clf_intercept,
  }

recent_60_dates = daily_close_df.index[-60:].tolist()
s_tw = safe_series_tail(daily_close_df, "Taiwan_TAIEX")
s_wti = safe_series_tail(daily_close_df, "WTI_Crude")
s_ovx = safe_series_tail(daily_close_df, "CBOE_OVX")

live_tw_close = float(s_tw.iloc[-1]) if len(s_tw) > 0 else 23000.0
live_wti_val = float(s_wti.iloc[-1]) if len(s_wti) > 0 else 70.0
live_ovx_val = float(s_ovx.iloc[-1]) if len(s_ovx) > 0 else 30.0

daily_live_payload = {
    "build_token": build_token,
    "update_timestamp": f"{now_str} (排程群組: {target_group})",
    "latest_trade_date": (
        str(daily_close_df.index[-1]) if not daily_close_df.empty else now_str[:10]
    ),
    "live_wti": round(live_wti_val, 2),
    "live_ovx": round(live_ovx_val, 2),
    "recent_dates": recent_60_dates,
    "layout_meta": {
        "latest_version": f"{LAYOUT_VERSION}-{build_token}",
        "base_version": LAYOUT_VERSION,
        "build_token": build_token,
        "pending_since_epoch": pending_since_epoch,
        "user_decision": user_decision,
        "push_public_layout": push_public_layout,
        "layout_status_label": layout_status_label,
        "changelog": LAYOUT_CHANGELOG,
        "last_data_sync_at": now_str,
    },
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

for c in all_market_keys:
  info = ALL_MARKETS[c]
  m_info = model_params["countries"][c]
  s_o = safe_series_tail(daily_open_df, c)
  s_c = safe_series_tail(daily_close_df, c)

  if len(s_c) == 0:
    c_close = info.get("buffett_base_pt", 2500.0)
    c_open = c_close
    c_prev = c_close
    prev_open = c_close
    c_date = daily_live_payload["latest_trade_date"]
    prev_date = c_date
  else:
    c_close = float(s_c.iloc[-1])
    c_open = float(s_o.iloc[-1]) if len(s_o) > 0 else c_close
    if len(s_c) >= 2:
      c_prev = float(s_c.iloc[-2])
      prev_date = str(s_c.index[-2])
    else:
      c_prev = c_open
      prev_date = str(s_c.index[-1])
    prev_open = float(s_o.iloc[-2]) if len(s_o) >= 2 else c_open
    c_date = str(s_c.index[-1])

  day_chg = ((c_close - c_prev) / c_prev * 100) if c_prev else 0.0
  day_diff_pt = c_close - c_prev
  intraday_diff_pt = c_close - c_open
  intraday_pct = ((c_close - c_open) / c_open * 100) if c_open else 0.0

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
    favored_sectors = info["favored_bear"]
    sector_reason = info["reason_bear"]
    sector_weights = info["sector_weights_bear"]
  elif pred_ret >= 0.008 and bear_prob < 0.30:
    sig = "多頭延續 (偏多看待)"
    badge = "badge-success"
    favored_sectors = info["favored_bull"]
    sector_reason = info["reason_bull"]
    sector_weights = info["sector_weights_bull"]
  else:
    sig = "區間震盪 (中性觀望)"
    badge = "badge-warn"
    favored_sectors = (
        f"{info['favored_bull'].split('、')[0]} 與 "
        f"{info['favored_bear'].split('、')[0]}"
    )
    sector_reason = (
        "目前多空與波動訊號處於中性震盪區間，資金兼具成長題材與防禦配置需求，"
        "建議採均衡配置並留意單日開收振幅與成交量能變化。"
    )
    sector_weights = [
        round((a + b) / 2)
        for a, b in zip(info["sector_weights_bull"], info["sector_weights_bear"])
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

  rec_o = (
      daily_open_df[c]
      .reindex(recent_60_dates)
      .ffill()
      .fillna(c_open)
      .round(2)
      .tolist()
      if (not daily_open_df.empty and c in daily_open_df.columns)
      else [round(c_open, 2)] * len(recent_60_dates)
  )
  rec_c = (
      daily_close_df[c]
      .reindex(recent_60_dates)
      .ffill()
      .fillna(c_close)
      .round(2)
      .tolist()
      if (not daily_close_df.empty and c in daily_close_df.columns)
      else [round(c_close, 2)] * len(recent_60_dates)
  )

  daily_live_payload["markets"][c] = {
      "name": info["name"],
      "is_extra": c in EXTRA_CORR_CONFIG,
      "corr_ref": info.get("corr_ref", "核心市場"),
      "corr_est": info.get("corr_est", 1.0),
      "close_cst": info["close_cst"],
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
      "sector_share": info["sector_share"],
      "core_sectors": info["core_sectors"],
      "outlook": info["outlook"],
      "strengths": info["strengths"],
      "weaknesses": info["weaknesses"],
      "cycle_phase": info["cycle_phase"],
      "cycle_profile": info["cycle_profile"],
      "cycle_future": info["cycle_future"],
      "ai_trend_note": info["ai_trend_note"],
      "ai_recommendation": info["ai_recommendation"],
      "pred_ret_pct": round(pred_ret * 100, 2),
      "target_pt": round(target_pt, 2),
      "bear_prob_pct": round(bear_prob * 100, 1),
      "signal": sig,
      "badge": badge,
      "recent_open": rec_o,
      "recent_close": rec_c,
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
<meta name="build-token" content="{build_token}">
<title>台股、G7 與中港跨國股市量化預測與總經估值自動更新儀表板</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<style>
  :root {{
    --primary: #1b365d; --secondary: #2b547e; --accent: #0ea5e9;
    --bg: #f1f5f9; --card: #ffffff; --text: #1e293b; --muted: #64748b;
    --up: #dc2626; --down: #16a34a;
    --danger: #dc2626; --success: #16a34a; --warning: #d97706; --border: #e2e8f0;
  }}
  * {{ box-sizing: border-box; font-family: "Microsoft JhengHei", "Segoe UI", sans-serif; }}
  body {{ margin: 0; background: var(--bg); color: var(--text); padding-top: 12px; }}
  header {{
    background: linear-gradient(135deg, var(--primary), #0f172a);
    color: white; padding: 20px 185px 20px 32px; display: flex; justify-content: space-between; align-items: center;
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
  .btn-tab.active-extra {{ background: #b45309; color: white; border-color: #b45309; }}
  .btn-tab.active-stock {{ background: #1d4ed8; color: white; border-color: #1d4ed8; }}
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
  .extra-banner {{
    background: #fffbeb; border: 1px solid #fde68a; border-left: 5px solid #d97706;
    border-radius: 8px; padding: 14px 18px; font-size: 13.5px; color: #78350f;
  }}
  .stock-banner {{
    background: #eff6ff; border: 1px solid #bfdbfe; border-left: 5px solid #1d4ed8;
    border-radius: 8px; padding: 16px 18px; font-size: 13.5px; color: #1e3a8a;
  }}
  .stock-search-grid {{
    display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 12px; margin-top: 12px; align-items: end;
  }}
  .quick-chips {{
    display: flex; flex-wrap: wrap; gap: 8px; margin-top: 12px; align-items: center;
  }}
  .quick-chip {{
    padding: 5px 11px; border-radius: 999px; border: 1px solid #93c5fd; background: #ffffff;
    color: #1e3a8a; font-size: 12px; font-weight: 600; cursor: pointer;
  }}
  .quick-chip:hover {{ background: #dbeafe; }}
  .multi-country-checks {{ display: flex; flex-wrap: wrap; gap: 10px; margin-top: 10px; align-items: center; }}
  .chk-pill {{
    display: inline-flex; align-items: center; gap: 6px; padding: 6px 11px;
    border-radius: 999px; background: #ffffff; border: 1px solid #5eead4;
    font-size: 12.5px; font-weight: 600; cursor: pointer; color: #0f172a;
  }}
  .chk-pill-extra {{ border-color: #f59e0b; background: #fffbeb; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 20px; }}
  .kpi-card {{ background: var(--card); border-radius: 12px; padding: 16px 20px; border: 1px solid var(--border); }}
  .kpi-title {{ font-size: 12.5px; color: var(--muted); font-weight: bold; }}
  .kpi-val {{ font-size: 24px; font-weight: 800; margin: 6px 0 4px; color: var(--primary); }}
  .kpi-sub {{ font-size: 12px; color: var(--muted); }}
  .card {{ background: var(--card); border-radius: 12px; padding: 20px; border: 1px solid var(--border); margin-bottom: 20px; }}
  .card h2 {{ margin: 0 0 14px; font-size: 16.5px; color: var(--primary); border-left: 4px solid var(--accent); padding-left: 10px; }}
  .analysis-box {{ background: #f8fafc; border-left: 4px solid var(--primary); padding: 14px 18px; border-radius: 0 8px 8px 0; line-height: 1.75; font-size: 14px; }}
  .ai-box {{
    background: #f0f9ff; border: 1px solid #bae6fd; border-left: 4px solid #0284c7;
    padding: 15px 18px; border-radius: 8px; line-height: 1.75; font-size: 14px; color: #0f172a;
  }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{ background: var(--primary); color: white; padding: 10px 10px; text-align: right; }}
  th:first-child, td:first-child {{ text-align: left; }}
  td {{ padding: 10px 10px; border-bottom: 1px solid var(--border); text-align: right; }}
  tr.highlight-tw {{ background: #eff6ff; font-weight: bold; }}
  .badge {{ padding: 4px 9px; border-radius: 999px; font-size: 11.5px; font-weight: bold; display: inline-block; }}
  .badge-danger {{ background: #fee2e2; color: #b91c1c; }}
  .badge-success {{ background: #dcfce7; color: #15803d; }}
  .badge-warn {{ background: #fef3c7; color: #b45309; }}
  .badge-info {{ background: #dbeafe; color: #1d4ed8; }}
  .chg-up {{ color: var(--up) !important; font-weight: bold; }}
  .chg-down {{ color: var(--down) !important; font-weight: bold; }}
  .chg-flat {{ color: var(--text) !important; font-weight: bold; }}
  .charts-two {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }}
  @media (max-width: 960px) {{ .charts-two {{ grid-template-columns: 1fr; }} }}
  .hidden {{ display: none !important; }}

  .floating-release-btn {{
    position: fixed; top: 16px; right: 20px; z-index: 950;
    padding: 10px 18px; border-radius: 10px; border: 1px solid #cbd5e1;
    background: rgba(15, 23, 42, 0.92); color: #ffffff; font-size: 13.5px;
    font-weight: 700; cursor: pointer; box-shadow: 0 4px 14px rgba(0,0,0,0.22);
  }}
  .floating-release-btn.pending {{
    background: rgba(180, 83, 9, 0.96); border-color: #fde68a; color: #ffffff;
  }}
  .release-modal-backdrop {{
    position: fixed; inset: 0; background: rgba(15, 23, 42, 0.55);
    z-index: 1000; display: flex; align-items: center; justify-content: center; padding: 16px;
  }}
  .release-modal {{
    width: 100%; max-width: 580px; background: #ffffff; border-radius: 12px;
    padding: 22px; box-shadow: 0 16px 40px rgba(0,0,0,0.28); border: 1px solid #cbd5e1;
  }}
  .release-modal h3 {{ margin: 0 0 8px; font-size: 17px; color: var(--primary); }}
  .release-modal p {{ margin: 0 0 12px; font-size: 13px; color: var(--muted); line-height: 1.65; }}
  .release-modal ul {{ margin: 0 0 16px; padding-left: 20px; font-size: 13.5px; line-height: 1.7; }}
  .release-actions {{ display: flex; justify-content: flex-end; gap: 10px; flex-wrap: wrap; }}
  .btn-cancel-push {{
    padding: 10px 14px; border-radius: 8px; border: 1px solid #fca5a5;
    background: #fef2f2; color: #b91c1c; font-weight: bold; cursor: pointer;
  }}
</style>
</head>
<body>

<header>
  <div>
    <h1>台股、G7 與中港跨國股市量化預測與總經估值自動更新儀表板</h1>
    <div class="sub">整合分時段自動盤後更新、計量熊市預警、總經估值、景氣循環、AI 智慧對比與全球個股即時／基本面查詢</div>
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
        <button class="btn-tab" id="btnScopeExtra" onclick="setScope('EXTRA')">模式七：高關聯其他市場擴充</button>
        <button class="btn-tab" id="btnScopeStock" onclick="setScope('STOCK')">模式八：全球個股即時與基本面查詢</button>
      </div>
      <div class="tab-group" id="subFuncGroup">
        <span class="tab-label">2. 分析功能：</span>
        <button class="btn-tab active-green" id="btnFuncPredict" onclick="setFunc('PREDICT')">自訂情境輸入預測</button>
        <button class="btn-tab" id="btnFuncHistory" onclick="setFunc('HISTORY')">特定年月歷史分析</button>
      </div>
    </div>

    <div id="dailyLiveRow" class="live-banner">
      <div>
        <strong>🟢 分時段盤後自動排程與景氣循環追蹤：</strong>系統依據各地收盤時間自動更新，並提供各國景氣循環階段、景氣樣貌與未來趨勢。
      </div>
      <div style="display:flex; gap:8px; align-items:center;">
        <label style="font-weight:bold;">檢視日線與景氣市場：</label>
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
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
        <div>
          <strong>🔀 多國對比與單國產業前瞻：</strong>勾選 <strong>1 個國家</strong> 檢視產業佔比與前瞻；勾選 <strong>2 個以上國家</strong> 進行詳細跨國對比、重合產業優劣勢與下方 <strong>AI 智慧對比</strong>。
        </div>
        <button type="button" class="btn-tab" onclick="toggleExtraInCompare()">
          <span id="btnToggleExtraInCompareText">＋ 擴充其他高關聯國家</span>
        </button>
      </div>
      <div class="multi-country-checks" id="compareCheckboxes"></div>
    </div>

    <div id="extraRow" class="extra-banner hidden">
      <div>
        <strong>🌐 高關聯非既有市場擴充（排除台股、G7、中港）：</strong>挑選與既有市場關聯性較高的代表指數，確認後可即時連動至模式六進行對比、AI 智慧對比與圖表分析（非既有國家平時不常駐於模式六）。
      </div>
      <div class="multi-country-checks" id="extraCheckboxes"></div>
      <div style="margin-top:10px; display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" class="btn-run" onclick="applyExtraToModeSix()">套用至模式六對比並前往</button>
        <button type="button" class="btn-tab" onclick="clearExtraFromModeSix()">清除非常駐擴充</button>
      </div>
    </div>

    <div id="stockRow" class="stock-banner hidden">
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
        <div>
          <strong>🏢 全球個股即時／收盤價與基本面查詢：</strong>不限台股，支援 <strong>全市場統一搜尋</strong> 或 <strong>依國家市場分類搜尋</strong>；處於盤中自動顯示「盤中即時股價」，盤後顯示「最新收盤價」，並完整呈現產業類別、公司資訊、EPS 與本益比 (PE)。
        </div>
        <div style="display:flex; gap:6px; flex-wrap:wrap;">
          <button type="button" class="btn-tab active" id="btnStockModeUnified" onclick="setStockSearchLayout('UNIFIED')">全市場統一搜尋欄</button>
          <button type="button" class="btn-tab" id="btnStockModeByCountry" onclick="setStockSearchLayout('BY_COUNTRY')">分國家搜尋欄</button>
        </div>
      </div>

      <div id="stockUnifiedBox" class="stock-search-grid">
        <div class="field" style="grid-column: span 2;">
          <label>輸入全球任意公司代號或名稱（例：2330.TW、2303.TW、3026、聯電、NVDA、AAPL、7203.T、0700.HK、600519.SS）</label>
          <input type="text" id="stockUnifiedInput" placeholder="輸入代號或中英文名稱，按 Enter 或點擊查詢..." onkeydown="if(event.key==='Enter') executeStockSearch()">
        </div>
        <div style="display:flex; gap:8px;">
          <button type="button" class="btn-run" onclick="executeStockSearch()">查詢即時／收盤與財報</button>
        </div>
      </div>

      <div id="stockByCountryBox" class="stock-search-grid hidden">
        <div class="field">
          <label>1. 選擇國家／交易所</label>
          <select id="stockCountryFilter" onchange="onStockCountryFilterChange()">
            <option value="TW">台灣股市 (.TW / .TWO)</option>
            <option value="US">美國股市 (NYSE / NASDAQ)</option>
            <option value="JP">日本股市 (.T)</option>
            <option value="HK">香港股市 (.HK)</option>
            <option value="CN">中國 A 股 (.SS / .SZ)</option>
            <option value="EU">歐洲市場 (.L / .DE / .PA / .MI)</option>
            <option value="CA">加拿大市場 (.TO)</option>
          </select>
        </div>
        <div class="field">
          <label>2. 輸入該國股票代號或公司名稱</label>
          <input type="text" id="stockCountryInput" placeholder="輸入純數字或代號（如 2330、2303、3026、NVDA、7203）..." onkeydown="if(event.key==='Enter') executeStockSearch()">
        </div>
        <div style="display:flex; gap:8px;">
          <button type="button" class="btn-run" onclick="executeStockSearch()">查詢該國個股</button>
        </div>
      </div>

      <div class="quick-chips" id="stockQuickChips"></div>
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

  <div class="card hidden" id="aiSmartCompareCard">
    <h2 id="aiSmartCompareTitle">AI 智慧對比：優劣勢、未來發展趨勢與推薦走向</h2>
    <div class="ai-box" id="aiSmartCompareText"></div>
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

  <div class="card" id="extraChartCard">
    <h2 id="chart3Title">各模式延伸分析圖表</h2>
    <canvas id="chart3" height="95"></canvas>
  </div>
</div>

<!-- RELEASE_CONTROLS_START -->
<button type="button" id="floatingReleaseBtn" class="floating-release-btn" onclick="openReleaseModal()">
  版面確認
</button>

<div id="releaseModalBackdrop" class="release-modal-backdrop hidden">
  <div class="release-modal">
    <h3 id="releaseModalTitle">版面配置更新功能清單與確認</h3>
    <p id="releaseModalDesc"></p>
    <ul id="releaseChangelogList"></ul>
    <div id="releaseStatusNote" style="font-size:12.5px; color:#334155; background:#f8fafc; padding:8px 12px; border-radius:8px; margin-bottom:14px;"></div>
    <div class="release-actions">
      <button type="button" class="btn-cancel-push" onclick="cancelPushToPublic()">取消推送至公開頁</button>
      <button type="button" class="btn-tab" onclick="closeReleaseModalOnly()">關閉</button>
      <button type="button" class="btn-run" onclick="confirmAndPushNow()">確認推送至公開頁</button>
    </div>
  </div>
</div>
<!-- RELEASE_CONTROLS_END -->

<script>
const MODELS = {json_models};
const HISTORY = {json_history};
const DAILY = {json_daily};
const MACRO = {json_macro};
const CORE_KEYS = MODELS.core_keys || Object.keys(MODELS.countries).filter(k => !MODELS.countries[k].is_extra);
const EXTRA_KEYS = MODELS.extra_keys || Object.keys(MODELS.countries).filter(k => MODELS.countries[k].is_extra);
const ALL_KEYS = [...CORE_KEYS, ...EXTRA_KEYS];

const COLOR_UP = '#dc2626';
const COLOR_DOWN = '#16a34a';
const COLOR_FLAT = '#1b365d';

const STOCK_DIRECTORY = [
  {{ symbol: '2330.TW', name: '台積電 (TSMC)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '科技／半導體', industry: '晶圓代工與先進製程', eps: 45.25, pe: 23.8, pb: 6.4, divYield: 1.48, mktCap: '27.8 兆 TWD', summary: '全球最大專業積體電路製造服務企業，主導先進製程（3nm/2nm）與 CoWoS 先進封裝，為全球 AI 晶片與高效能運算核心供應商。', aliases: ['2330', '台積電', 'tsmc'] }},
  {{ symbol: '2303.TW', name: '聯電 (UMC)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '科技／半導體', industry: '成熟與特殊製程晶圓代工', eps: 3.92, pe: 12.6, pb: 1.18, divYield: 5.75, mktCap: '6,220 億 TWD', summary: '台灣老牌晶圓代工大廠，專注於特殊製程、車用晶片、電源管理與射頻／顯示驅動晶片代工。', aliases: ['2303', '聯電', 'umc'] }},
  {{ symbol: '3026.TW', name: '禾伸堂 (Holy Stone)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '科技／被動元件', industry: 'MLCC 積層陶瓷電容與代理通路', eps: 6.45, pe: 15.8, pb: 1.65, divYield: 4.50, mktCap: '1,620 億 TWD', summary: '台灣積層陶瓷電容（MLCC）製造與電子零組件代理商，產品應用涵蓋工業、車用、網通與電源管理。', aliases: ['3026', '禾伸堂', 'holy stone'] }},
  {{ symbol: '2317.TW', name: '鴻海 (Hon Hai)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '科技／電子代工', industry: 'AI 伺服器與消費電子組裝', eps: 11.45, pe: 17.6, pb: 1.72, divYield: 2.75, mktCap: '2.79 兆 TWD', summary: '全球最大電子代工服務商，近年積極擴張雲端 AI 伺服器機櫃、電動車平台與關鍵零組件布局。', aliases: ['2317', '鴻海', 'foxconn'] }},
  {{ symbol: '2454.TW', name: '聯發科 (MediaTek)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '科技／IC 設計', industry: '行動晶片與邊緣 AI 單晶片', eps: 66.80, pe: 20.4, pb: 5.15, divYield: 3.85, mktCap: '2.18 兆 TWD', summary: '全球領先無晶圓廠半導體公司，專注智慧型手機 SoC、邊緣 AI 運算、車用電子與雲端 ASIC 晶片設計。', aliases: ['2454', '聯發科', 'mediatek'] }},
  {{ symbol: '2881.TW', name: '富邦金 (Fubon Financial)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '金融／保險', industry: '金控與人壽／銀行／證券', eps: 10.65, pe: 8.9, pb: 1.38, divYield: 3.45, mktCap: '1.28 兆 TWD', summary: '台灣資產規模與獲利領先的金融控股公司，旗下涵蓋富邦人壽、台北富邦銀行與富邦證券。', aliases: ['2881', '富邦金', 'fubon'] }},
  {{ symbol: '2412.TW', name: '中華電 (Chunghwa Telecom)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '通訊／防禦高息', industry: '電信網路與雲端資安服務', eps: 4.82, pe: 25.6, pb: 2.52, divYield: 3.88, mktCap: '9,560 億 TWD', summary: '台灣最大綜合電信服務商，具備高現金流穩定度與防禦抗跌特性，積極拓展企業專網與雲端資料中心。', aliases: ['2412', '中華電', 'cht'] }},
  {{ symbol: '2382.TW', name: '廣達 (Quanta Computer)', country: 'TW', exchange: 'TWSE 台灣證交所', currency: 'TWD', sector: '科技／伺服器代工', industry: 'AI 伺服器與筆記型電腦製造', eps: 14.80, pe: 20.5, pb: 5.40, divYield: 3.20, mktCap: '1.17 兆 TWD', summary: '全球雲端伺服器與筆電代工龍頭，為大型資料中心 AI 伺服器系統重要供應商。', aliases: ['2382', '廣達', 'quanta'] }},
  {{ symbol: 'NVDA', name: '輝達 (NVIDIA)', country: 'US', exchange: 'NASDAQ 美國納斯達克', currency: 'USD', sector: '科技／半導體', industry: 'AI 加速器 GPU 與資料中心運算', eps: 2.94, pe: 46.5, pb: 48.2, divYield: 0.03, mktCap: '3.42 兆 USD', summary: '全球 AI 運算架構與資料中心 GPU 領導廠商，憑藉 CUDA 軟體生態與 Blackwell 平台主導全球生成式 AI 基礎設施。', aliases: ['nvda', 'nvidia', '輝達'] }},
  {{ symbol: 'AAPL', name: '蘋果 (Apple)', country: 'US', exchange: 'NASDAQ 美國納斯達克', currency: 'USD', sector: '科技／消費電子', industry: '智慧終端硬體與數位服務生態', eps: 6.57, pe: 34.8, pb: 52.4, divYield: 0.44, mktCap: '3.48 兆 USD', summary: '全球消費性電子與作業系統生態龍頭，結合 iPhone、Mac、穿戴裝置與高毛利 App Store／雲端服務訂閱營收。', aliases: ['aapl', 'apple', '蘋果'] }},
  {{ symbol: 'MSFT', name: '微軟 (Microsoft)', country: 'US', exchange: 'NASDAQ 美國納斯達克', currency: 'USD', sector: '科技／雲端軟體', industry: '企業軟體與 Azure 雲端 AI 平台', eps: 12.15, pe: 35.2, pb: 11.4, divYield: 0.72, mktCap: '3.18 兆 USD', summary: '全球企業生產力軟體與公有雲巨頭，透過 Microsoft 365 Copilot 與 Azure AI 服務驅動企業級雲端成長。', aliases: ['msft', 'microsoft', '微軟'] }},
  {{ symbol: 'TSLA', name: '特斯拉 (Tesla)', country: 'US', exchange: 'NASDAQ 美國納斯達克', currency: 'USD', sector: '非必需消費／自駕能源', industry: '電動車、儲能系統與自動駕駛 AI', eps: 2.48, pe: 112.0, pb: 14.2, divYield: 0.00, mktCap: '1.05 兆 USD', summary: '全球純電動車與儲能系統領導品牌，並持續投入 FSD 全自動駕駛與人形機器人研發。', aliases: ['tsla', 'tesla', '特斯拉'] }},
  {{ symbol: 'BRK-B', name: '波克夏海瑟威 (Berkshire Hathaway)', country: 'US', exchange: 'NYSE 紐約證交所', currency: 'USD', sector: '金融／多元控股', industry: '產險再保、鐵路能源與價值投資', eps: 19.85, pe: 23.1, pb: 1.58, divYield: 0.00, mktCap: '9,950 億 USD', summary: '華倫·巴菲特領導之多元控股集團，旗下涵蓋保險浮存金業務、BNSF 鐵路、能源事業與大型藍籌股權投資組合。', aliases: ['brk', 'brk-b', 'brk.b', '波克夏', 'berkshire'] }},
  {{ symbol: '7203.T', name: '豐田汽車 (Toyota Motor)', country: 'JP', exchange: 'TSE 東京證交所', currency: 'JPY', sector: '汽車製造／工業', industry: '全球乘用車與油電混合動力龍頭', eps: 358.0, pe: 8.2, pb: 1.05, divYield: 2.95, mktCap: '42.5 兆 JPY', summary: '全球銷量領先的汽車製造集團，在油電混合動力（HEV）技術與全球供應鏈效率上具備顯著優勢。', aliases: ['7203', '7203.t', 'toyota', '豐田'] }},
  {{ symbol: '8035.T', name: '東京威力科創 (Tokyo Electron)', country: 'JP', exchange: 'TSE 東京證交所', currency: 'JPY', sector: '科技／半導體設備', industry: '晶圓製程塗佈顯影與蝕刻設備', eps: 1085.0, pe: 22.8, pb: 6.10, divYield: 2.15, mktCap: '11.4 兆 JPY', summary: '全球前四大半導體前段製程設備供應商，在塗佈／顯影機台具備極高全球市占率。', aliases: ['8035', '8035.t', 'tel', '東京威力科創'] }},
  {{ symbol: '0700.HK', name: '騰訊控股 (Tencent)', country: 'HK', exchange: 'HKEX 香港交易所', currency: 'HKD', sector: '通訊服務／網路科技', industry: '社群平台、數位遊戲與金融科技', eps: 22.40, pe: 18.2, pb: 3.85, divYield: 0.85, mktCap: '3.82 兆 HKD', summary: '中國最大數位娛樂與社群生態平台，核心業務涵蓋微信生態、遊戲、廣告與雲端企業服務。', aliases: ['0700', '700', '0700.hk', 'tencent', '騰訊'] }},
  {{ symbol: '0941.HK', name: '中國移動 (China Mobile)', country: 'HK', exchange: 'HKEX 香港交易所', currency: 'HKD', sector: '通訊／高息國企', industry: '電信營運與算力網路基礎設施', eps: 6.85, pe: 10.8, pb: 1.12, divYield: 6.45, mktCap: '1.58 兆 HKD', summary: '全球用戶規模最大電信營運商之一，具備高股息殖利率與穩健現金流，積極佈局算力網路與雲端業務。', aliases: ['0941', '941', '0941.hk', '中國移動'] }},
  {{ symbol: '600519.SS', name: '貴州茅台 (Kweichow Moutai)', country: 'CN', exchange: 'SSE 上海證交所', currency: 'CNY', sector: '必需消費／高端白酒', industry: '醬香型高端白酒釀造與品牌銷售', eps: 68.50, pe: 22.4, pb: 8.20, divYield: 3.25, mktCap: '1.92 兆 CNY', summary: '中國高端消費品牌代表，具備極高毛利率、品牌定價權與充沛自由現金流。', aliases: ['600519', '600519.ss', '茅台', '貴州茅台'] }},
  {{ symbol: '300750.SZ', name: '寧德時代 (CATL)', country: 'CN', exchange: 'SZSE 深圳證交所', currency: 'CNY', sector: '工業／新能源電池', industry: '動力電池與儲能電池系統研發製造', eps: 11.80, pe: 21.5, pb: 4.65, divYield: 1.95, mktCap: '1.12 兆 CNY', summary: '全球最大電動車動力電池與儲能系統供應商，市占率穩居全球第一。', aliases: ['300750', '300750.sz', '寧德時代', 'catl'] }},
  {{ symbol: 'ASML.AS', name: '艾司摩爾 (ASML)', country: 'EU', exchange: 'Euronext 歐洲泛歐交易所', currency: 'EUR', sector: '科技／半導體設備', industry: '極紫外光 (EUV) 微影曝光機', eps: 19.60, pe: 34.2, pb: 16.8, divYield: 0.92, mktCap: '2,680 億 EUR', summary: '全球唯一極紫外光（EUV）微影設備供應商，為全球先進製程晶圓廠不可或缺的關鍵設備商。', aliases: ['asml', 'asml.as', '艾司摩爾'] }},
  {{ symbol: 'SAP.DE', name: '思愛普 (SAP)', country: 'EU', exchange: 'XETRA 德國法蘭克福', currency: 'EUR', sector: '科技／企業軟體', industry: 'ERP 企業資源規劃與雲端軟體', eps: 4.65, pe: 48.0, pb: 6.20, divYield: 0.98, mktCap: '2,620 億 EUR', summary: '歐洲市值最大科技企業與全球企業資源規劃（ERP）軟體龍頭，持續推進雲端轉型與商業 AI。', aliases: ['sap', 'sap.de', '思愛普'] }},
  {{ symbol: 'RY.TO', name: '加拿大皇家銀行 (Royal Bank of Canada)', country: 'CA', exchange: 'TSX 多倫多證交所', currency: 'CAD', sector: '金融／銀行', industry: '商業銀行、財富管理與資本市場', eps: 12.10, pe: 14.2, pb: 1.95, divYield: 3.35, mktCap: '2,420 億 CAD', summary: '加拿大市值最大商業銀行，業務橫跨零售銀行、財富管理與北美資本市場。', aliases: ['ry', 'ry.to', 'rbc', '加拿大皇家銀行'] }},
];

let currentScope = 'DAILY';
let currentFunc = 'PREDICT';
let selectedCountryKey = 'Taiwan_TAIEX';
let compareSelectedKeys = ['Taiwan_TAIEX', 'China_CSI300'];
let extraExpandedInCompare = false;
let extraPickedKeys = ['Korea_KOSPI'];
let stockSearchLayout = 'UNIFIED';
let currentStockData = null;
let stockQuerySeq = 0;
const stockQuoteCache = new Map();
let chart1Instance = null;
let chart2Instance = null;
let chart3Instance = null;

function getLayoutVer() {{
  return (DAILY.layout_meta && DAILY.layout_meta.latest_version) || 'default';
}}

function getDecisionKey() {{
  return `layout_decision_${{getLayoutVer()}}`;
}}

function getPendingStartKey() {{
  return `layout_pending_start_${{getLayoutVer()}}`;
}}

function ensurePendingStart() {{
  const key = getPendingStartKey();
  let startMs = Number(localStorage.getItem(key));
  if (!Number.isFinite(startMs) || startMs <= 0) {{
    const metaMs = (DAILY.layout_meta && DAILY.layout_meta.pending_since_epoch)
      ? Number(DAILY.layout_meta.pending_since_epoch) * 1000
      : Date.now();
    startMs = metaMs;
    localStorage.setItem(key, String(startMs));
  }}
  return startMs;
}}

function syncLatestBuildState() {{
  const token = (DAILY && DAILY.build_token) || '';
  if (!token) return;
  const lastToken = sessionStorage.getItem('last_seen_build_token');
  if (lastToken && lastToken !== token) {{
    localStorage.removeItem(getPendingStartKey());
  }}
  sessionStorage.setItem('last_seen_build_token', token);
}}

function evaluatePushState() {{
  const decision = localStorage.getItem(getDecisionKey()) || 'pending';
  const startMs = ensurePendingStart();
  const elapsedMs = Math.max(0, Date.now() - startMs);
  const tenMinMs = 10 * 60 * 1000;

  if (decision === 'confirmed') {{
    return {{ decision: 'confirmed', pushPublic: true, remainMs: 0, label: '已確認（立即推送公開頁）' }};
  }}
  if (decision === 'cancelled') {{
    return {{ decision: 'cancelled', pushPublic: false, remainMs: 0, label: '已取消推送至公開頁（排程仍更新最新資料）' }};
  }}
  if (elapsedMs >= tenMinMs) {{
    return {{ decision: 'auto_timeout', pushPublic: true, remainMs: 0, label: '逾 10 分鐘未確認，已自動推送公開頁' }};
  }}
  return {{ decision: 'pending', pushPublic: false, remainMs: tenMinMs - elapsedMs, label: '待確認中（逾 10 分鐘未確認將自動推送公開頁）' }};
}}

function updateReleaseButtonAppearance() {{
  const btn = document.getElementById('floatingReleaseBtn');
  if (!btn) return;
  const st = evaluatePushState();
  btn.classList.toggle('pending', st.decision === 'pending');
  if (st.decision === 'confirmed') btn.innerText = '版面已確認（已推送）';
  else if (st.decision === 'cancelled') btn.innerText = '已取消推送公開頁';
  else if (st.decision === 'auto_timeout') btn.innerText = '逾10分已自動推送';
  else btn.innerText = '版面確認';
}}

function openReleaseModal() {{
  const meta = DAILY.layout_meta || {{}};
  const ver = meta.latest_version || '最新版本';
  const items = meta.changelog || [
    '確認頁三鍵配置：確認推送至公開頁、關閉、取消推送至公開頁',
    '按下確認後立即推送公開頁；逾 10 分鐘未確認則自動推送公開頁'
  ];
  const st = evaluatePushState();
  const remSec = Math.ceil(st.remainMs / 1000);
  const mm = Math.floor(remSec / 60);
  const ss = remSec % 60;

  document.getElementById('releaseModalTitle').innerText = `版面配置更新功能清單（版本：${{ver}}）`;
  document.getElementById('releaseModalDesc').innerHTML =
    `按下確認前，先告知本次版面配置更新功能：<br>` +
    `• <b>確認推送至公開頁</b>：確認此次變動並立即推送至公開頁，免等 10 分鐘。<br>` +
    `• <b>關閉</b>：僅關閉此確認頁視窗，不變更推送狀態。<br>` +
    `• <b>取消推送至公開頁</b>：取消本次版面推送至公開頁（背景自動排程仍照常推送最新資料）。`;
  document.getElementById('releaseChangelogList').innerHTML = items.map(x => `<li>${{x}}</li>`).join('');
  document.getElementById('releaseStatusNote').innerHTML =
    `目前狀態：<b>${{st.label}}</b>` +
    (st.decision === 'pending' ? `（倒數：<b>${{mm}} 分 ${{ss}} 秒</b>）` : '') +
    `<br>最近資料同步：${{meta.last_data_sync_at || DAILY.update_timestamp}}`;
  document.getElementById('releaseModalBackdrop').classList.remove('hidden');
}}

function closeReleaseModalOnly() {{
  document.getElementById('releaseModalBackdrop').classList.add('hidden');
}}

function cancelPushToPublic() {{
  localStorage.setItem(getDecisionKey(), 'cancelled');
  if (typeof window.onLayoutDecisionSync === 'function') {{
    window.onLayoutDecisionSync('cancelled', getLayoutVer());
  }}
  updateReleaseButtonAppearance();
  document.getElementById('releaseModalBackdrop').classList.add('hidden');
}}

function confirmAndPushNow() {{
  localStorage.setItem(getDecisionKey(), 'confirmed');
  localStorage.setItem(`layout_confirmed_at_${{getLayoutVer()}}`, new Date().toISOString());
  if (typeof window.onLayoutDecisionSync === 'function') {{
    window.onLayoutDecisionSync('confirmed', getLayoutVer());
  }}
  updateReleaseButtonAppearance();
  document.getElementById('releaseModalBackdrop').classList.add('hidden');
}}

setInterval(() => {{
  updateReleaseButtonAppearance();
}}, 10000);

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

function setStockSearchLayout(mode) {{
  stockSearchLayout = mode;
  document.getElementById('btnStockModeUnified').classList.toggle('active', mode === 'UNIFIED');
  document.getElementById('btnStockModeByCountry').classList.toggle('active', mode === 'BY_COUNTRY');
  document.getElementById('stockUnifiedBox').classList.toggle('hidden', mode !== 'UNIFIED');
  document.getElementById('stockByCountryBox').classList.toggle('hidden', mode !== 'BY_COUNTRY');
  renderStockQuickChips();
}}

function onStockCountryFilterChange() {{
  renderStockQuickChips();
}}

function renderStockQuickChips() {{
  const box = document.getElementById('stockQuickChips');
  if (!box) return;
  const cFilter = document.getElementById('stockCountryFilter') ? document.getElementById('stockCountryFilter').value : 'TW';
  const list = stockSearchLayout === 'UNIFIED'
    ? STOCK_DIRECTORY.filter(x => ['2330.TW', '2303.TW', '3026.TW', '2317.TW', 'NVDA', 'AAPL', 'MSFT', '7203.T', '0700.HK', '600519.SS', 'ASML.AS'].includes(x.symbol))
    : STOCK_DIRECTORY.filter(x => x.country === cFilter);
  box.innerHTML = `<span style="font-size:12px; font-weight:bold; color:#1e40af;">快速點選代表公司：</span>` +
    list.map(item => `<button type="button" class="quick-chip" onclick="quickPickStock('${{item.symbol}}')">${{item.symbol}} ${{item.name.split(' ')[0]}}</button>`).join('');
}}

function quickPickStock(sym) {{
  if (stockSearchLayout === 'UNIFIED') {{
    document.getElementById('stockUnifiedInput').value = sym;
  }} else {{
    document.getElementById('stockCountryInput').value = sym;
  }}
  executeStockSearch(sym);
}}

function normalizeStockSymbol(rawQuery, countryCode = null) {{
  const q = (rawQuery || '').trim();
  if (!q) return '2330.TW';
  const qLower = q.toLowerCase();
  const matched = STOCK_DIRECTORY.find(item =>
    item.symbol.toLowerCase() === qLower ||
    item.name.toLowerCase().includes(qLower) ||
    item.aliases.some(a => a.toLowerCase() === qLower)
  );
  if (matched) return matched.symbol;

  const upper = q.toUpperCase();
  if (upper.includes('.')) return upper;
  if (countryCode === 'TW' || /^\d{{4,6}}$/.test(upper)) {{
    if (countryCode === 'HK') return upper.padStart(4, '0') + '.HK';
    if (countryCode === 'JP') return upper + '.T';
    if (countryCode === 'CN') return (upper.startsWith('6') ? upper + '.SS' : upper + '.SZ');
    return upper + '.TW';
  }}
  if (countryCode === 'JP') return upper + '.T';
  if (countryCode === 'HK') return upper.padStart(4, '0') + '.HK';
  if (countryCode === 'CA') return upper + '.TO';
  return upper;
}}

function fetchJsonWithTimeout(url, timeoutMs = 2500) {{
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  return fetch(url, {{ cache: 'no-store', signal: controller.signal }})
    .then(resp => {{
      clearTimeout(timer);
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      return resp.json();
    }})
    .catch(err => {{
      clearTimeout(timer);
      throw err;
    }});
}}

function inferMarketBySymbol(symbol) {{
  const u = (symbol || '').toUpperCase();
  if (u.endsWith('.TW')) return {{ exchange: 'TWSE 台灣證券交易所 (上市)', currency: 'TWD', sector: '台灣上市企業', industry: '電子零組件／半導體／傳產' }};
  if (u.endsWith('.TWO')) return {{ exchange: 'TPEx 證券櫃檯買賣中心 (上櫃)', currency: 'TWD', sector: '台灣上櫃企業', industry: '半導體／光電／文創生技' }};
  if (u.endsWith('.T')) return {{ exchange: 'TSE 東京證交所', currency: 'JPY', sector: '日本上市企業', industry: '製造／科技／金融' }};
  if (u.endsWith('.HK')) return {{ exchange: 'HKEX 香港交易所', currency: 'HKD', sector: '香港上市企業', industry: '科技／金融／消費' }};
  if (u.endsWith('.SS') || u.endsWith('.SZ')) return {{ exchange: 'SSE / SZSE 中國 A 股', currency: 'CNY', sector: '中國上市企業', industry: '製造／消費／科技' }};
  if (u.endsWith('.TO')) return {{ exchange: 'TSX 多倫多證交所', currency: 'CAD', sector: '加拿大上市企業', industry: '金融／能源／礦業' }};
  return {{ exchange: 'US / 全球交易所', currency: 'USD', sector: '全球上市企業', industry: '科技／金融／消費' }};
}}

async function fetchTwOfficialStock(code4) {{
  const misUrl = `https://mis.twse.com.tw/stock/api/getStockInfo.jsp?ex_ch=tse_${{code4}}.tw|otc_${{code4}}.tw&json=1&delay=0&_=${{Date.now()}}`;
  const proxyUrls = [
    `https://api.allorigins.win/raw?url=${{encodeURIComponent(misUrl)}}`,
    `https://corsproxy.io/?${{encodeURIComponent(misUrl)}}`
  ];

  let misJson = null;
  try {{
    misJson = await Promise.any(proxyUrls.map(u => fetchJsonWithTimeout(u, 3500)));
  }} catch (e) {{}}

  if (!misJson || !Array.isArray(misJson.msgArray) || misJson.msgArray.length === 0) {{
    return null;
  }}

  const item = misJson.msgArray.find(x => x && x.c === code4 && (x.z !== '-' || x.y !== '-')) || misJson.msgArray[0];
  if (!item || !item.n) return null;

  const isOtc = (item.ex === 'otc');
  const fullSym = `${{code4}}.${{isOtc ? 'TWO' : 'TW'}}`;
  const prevClose = parseFloat(item.y) || 0;
  const openPrice = parseFloat(item.o) || prevClose;
  const dayHigh = parseFloat(item.h) || prevClose;
  const dayLow = parseFloat(item.l) || prevClose;
  const lastTrade = parseFloat(item.z);
  const price = (Number.isFinite(lastTrade) && lastTrade > 0) ? lastTrade : prevClose;
  if (!price || price <= 0) return null;

  const chgPt = prevClose ? (price - prevClose) : 0;
  const chgPct = prevClose ? (chgPt / prevClose * 100) : 0;

  const twNow = new Date(new Date().toLocaleString('en-US', {{ timeZone: 'Asia/Taipei' }}));
  const dayOfWeek = twNow.getDay();
  const hhmm = twNow.getHours() * 100 + twNow.getMinutes();
  const isIntraday = (dayOfWeek >= 1 && dayOfWeek <= 5 && hhmm >= 900 && hhmm <= 1335 && Number.isFinite(lastTrade) && lastTrade > 0);

  let pe = null, pb = null, divYield = null, eps = null;
  try {{
    const startDt = new Date(Date.now() - 14 * 86400000).toISOString().slice(0, 10);
    const fmUrl = `https://api.finmindtrade.com/api/v4/data?dataset=TaiwanStockPER&data_id=${{code4}}&start_date=${{startDt}}`;
    const fmData = await fetchJsonWithTimeout(fmUrl, 3000);
    if (fmData && Array.isArray(fmData.data) && fmData.data.length > 0) {{
      const latestPer = fmData.data[fmData.data.length - 1];
      if (latestPer.PER > 0) {{
        pe = Number(latestPer.PER);
        eps = +(price / pe).toFixed(2);
      }}
      if (latestPer.PBR > 0) pb = Number(latestPer.PBR);
      if (latestPer.dividend_yield >= 0) divYield = Number(latestPer.dividend_yield);
    }}
  }} catch (e) {{}}

  const dirInfo = STOCK_DIRECTORY.find(x => x.symbol.startsWith(code4 + '.'));
  return {{
    symbol: fullSym,
    name: (dirInfo && dirInfo.name) || `${{item.n}} (${{code4}})`,
    exchange: isOtc ? 'TPEx 台灣櫃買中心 (上櫃)' : 'TWSE 台灣證交所 (上市)',
    currency: 'TWD',
    marketState: isIntraday ? 'REGULAR' : 'POST',
    isIntraday,
    priceLabel: isIntraday ? '盤中即時股價' : '最新收盤價',
    price,
    prevClose,
    open: openPrice,
    high: dayHigh,
    low: dayLow,
    volume: Number(item.v) || 0,
    chgPt,
    chgPct,
    sector: (dirInfo && dirInfo.sector) || (isOtc ? '台灣上櫃企業' : '台灣上市企業'),
    industry: (dirInfo && dirInfo.industry) || item.nf || '台股公開發行公司',
    eps: eps !== null ? eps : (dirInfo ? dirInfo.eps : null),
    forwardEps: null,
    pe: pe !== null ? pe : (dirInfo ? dirInfo.pe : null),
    forwardPe: null,
    pb: pb !== null ? pb : (dirInfo ? dirInfo.pb : null),
    divYield: divYield !== null ? divYield : (dirInfo ? dirInfo.divYield : null),
    mktCap: (dirInfo && dirInfo.mktCap) || '依當日成交價計算',
    summary: (dirInfo && dirInfo.summary) || `${{item.nf || item.n}}（股票代號 ${{fullSym}}），掛牌於${{isOtc ? '台灣證券櫃檯買賣中心' : '台灣證券交易所'}}。`,
    dates: [item.d || DAILY.latest_trade_date],
    closes: [price],
    sourceTag: '台灣證交所／櫃買中心官方即時行情'
  }};
}}

async function fetchYahooChartSingle(sym) {{
  const chartUrl = `https://query1.finance.yahoo.com/v8/finance/chart/${{encodeURIComponent(sym)}}?range=1mo&interval=1d`;
  const endpoints = [
    `https://api.allorigins.win/raw?url=${{encodeURIComponent(chartUrl)}}`,
    `https://corsproxy.io/?${{encodeURIComponent(chartUrl)}}`,
    chartUrl
  ];
  const winner = await Promise.any(endpoints.map(u => fetchJsonWithTimeout(u, 3200)));
  if (winner && winner.chart && winner.chart.result && winner.chart.result[0]) {{
    return winner.chart.result[0];
  }}
  throw new Error('No chart result');
}}

async function fetchLiveStockQuote(symbol) {{
  const normSym = symbol.toUpperCase();
  if (stockQuoteCache.has(normSym)) {{
    return stockQuoteCache.get(normSym);
  }}

  const twMatch = normSym.match(/^(\d{{4,6}})\.(TW|TWO)$/);
  if (twMatch) {{
    const code4 = twMatch[1];
    const [twOfficial, yfChart] = await Promise.allSettled([
      fetchTwOfficialStock(code4),
      fetchYahooChartSingle(normSym).catch(() => fetchYahooChartSingle(`${{code4}}.TWO`))
    ]);

    if (twOfficial.status === 'fulfilled' && twOfficial.value) {{
      const res = twOfficial.value;
      if (yfChart.status === 'fulfilled' && yfChart.value) {{
        const quotes = (yfChart.value.indicators && yfChart.value.indicators.quote && yfChart.value.indicators.quote[0]) || {{}};
        const closes = (quotes.close || []).filter(v => typeof v === 'number' && Number.isFinite(v));
        const timestamps = yfChart.value.timestamp || [];
        if (closes.length > 1) {{
          res.closes = closes.slice(-22);
          res.dates = timestamps.slice(-22).map(ts => {{
            const d = new Date(ts * 1000);
            return `${{String(d.getMonth() + 1).padStart(2, '0')}}-${{String(d.getDate()).padStart(2, '0')}}`;
          }});
        }}
      }}
      stockQuoteCache.set(normSym, res);
      return res;
    }}
  }}

  let chartJson = null;
  try {{
    chartJson = await fetchYahooChartSingle(normSym);
  }} catch (e) {{
    if (normSym.endsWith('.TW')) {{
      try {{
        chartJson = await fetchYahooChartSingle(normSym.replace('.TW', '.TWO'));
      }} catch (e2) {{}}
    }}
  }}

  const dirInfo = STOCK_DIRECTORY.find(x => x.symbol.toUpperCase() === normSym);
  const inferred = inferMarketBySymbol(normSym);

  let resultObj = null;
  if (chartJson) {{
    const meta = chartJson.meta || {{}};
    const quotes = (chartJson.indicators && chartJson.indicators.quote && chartJson.indicators.quote[0]) || {{}};
    const closes = (quotes.close || []).filter(v => typeof v === 'number' && Number.isFinite(v));
    const opens = (quotes.open || []).filter(v => typeof v === 'number' && Number.isFinite(v));
    const timestamps = chartJson.timestamp || [];
    const dates = timestamps.map(ts => {{
      const d = new Date(ts * 1000);
      return `${{String(d.getMonth() + 1).padStart(2, '0')}}-${{String(d.getDate()).padStart(2, '0')}}`;
    }});

    const regPrice = Number(meta.regularMarketPrice) || (closes.length ? closes[closes.length - 1] : 0);
    const prevClose = Number(meta.chartPreviousClose || meta.previousClose) || (closes.length >= 2 ? closes[closes.length - 2] : regPrice);
    const openPrice = Number(meta.regularMarketOpen) || (opens.length ? opens[opens.length - 1] : prevClose);
    const dayHigh = Number(meta.regularMarketDayHigh) || regPrice;
    const dayLow = Number(meta.regularMarketDayLow) || regPrice;
    const volume = Number(meta.regularMarketVolume) || 0;
    const marketState = meta.marketState || 'POST';
    const isIntraday = (marketState === 'REGULAR');
    const chgPt = regPrice - prevClose;
    const chgPct = prevClose ? (chgPt / prevClose * 100) : 0;

    resultObj = {{
      symbol: meta.symbol || normSym,
      name: (dirInfo && dirInfo.name) || meta.longName || meta.shortName || normSym,
      exchange: (dirInfo && dirInfo.exchange) || meta.fullExchangeName || meta.exchangeName || inferred.exchange,
      currency: meta.currency || (dirInfo && dirInfo.currency) || inferred.currency,
      marketState,
      isIntraday,
      priceLabel: isIntraday ? '盤中即時股價' : '最新收盤價',
      price: regPrice,
      prevClose,
      open: openPrice,
      high: dayHigh,
      low: dayLow,
      volume,
      chgPt,
      chgPct,
      sector: (dirInfo && dirInfo.sector) || inferred.sector,
      industry: (dirInfo && dirInfo.industry) || inferred.industry,
      eps: dirInfo ? dirInfo.eps : null,
      forwardEps: null,
      pe: dirInfo ? dirInfo.pe : null,
      forwardPe: null,
      pb: dirInfo ? dirInfo.pb : null,
      divYield: dirInfo ? dirInfo.divYield : null,
      mktCap: dirInfo ? dirInfo.mktCap : '依即時市值計算',
      summary: (dirInfo && dirInfo.summary) || `${{meta.longName || normSym}} 為掛牌於 ${{meta.exchangeName || inferred.exchange}} 之上市櫃企業。`,
      dates: dates.slice(-22),
      closes: closes.slice(-22),
      sourceTag: '全球市場即時連線報價'
    }};
  }} else if (dirInfo) {{
    const estPrice = +(dirInfo.eps * dirInfo.pe).toFixed(2);
    resultObj = {{
      symbol: dirInfo.symbol,
      name: dirInfo.name,
      exchange: dirInfo.exchange,
      currency: dirInfo.currency,
      marketState: 'CLOSED',
      isIntraday: false,
      priceLabel: '最新收盤價（基準快取）',
      price: estPrice,
      prevClose: estPrice,
      open: estPrice,
      high: estPrice,
      low: estPrice,
      volume: 0,
      chgPt: 0,
      chgPct: 0,
      sector: dirInfo.sector,
      industry: dirInfo.industry,
      eps: dirInfo.eps,
      forwardEps: null,
      pe: dirInfo.pe,
      forwardPe: null,
      pb: dirInfo.pb,
      divYield: dirInfo.divYield,
      mktCap: dirInfo.mktCap,
      summary: dirInfo.summary,
      dates: DAILY.recent_dates.slice(-15),
      closes: Array(15).fill(estPrice),
      sourceTag: '內建基本面快取'
    }};
  }} else {{
    resultObj = {{
      symbol: normSym,
      name: `個股 ${{normSym}}`,
      exchange: inferred.exchange,
      currency: inferred.currency,
      marketState: 'CLOSED',
      isIntraday: false,
      priceLabel: '連線逾時（請重試）',
      price: 0,
      prevClose: 0,
      open: 0,
      high: 0,
      low: 0,
      volume: 0,
      chgPt: 0,
      chgPct: 0,
      sector: inferred.sector,
      industry: inferred.industry,
      eps: null,
      forwardEps: null,
      pe: null,
      forwardPe: null,
      pb: null,
      divYield: null,
      mktCap: '待連線取得',
      summary: `目前外部代理節點連線繁忙，請點擊「查詢即時／收盤與財報」重新抓取 ${{normSym}}。`,
      dates: DAILY.recent_dates.slice(-15),
      closes: Array(15).fill(0),
      sourceTag: '代理節點暫時逾時'
    }};
  }}

  if (resultObj.price > 0) {{
    stockQuoteCache.set(normSym, resultObj);
  }}
  return resultObj;
}}

async function executeStockSearch(explicitSymbol = null) {{
  const cFilter = document.getElementById('stockCountryFilter') ? document.getElementById('stockCountryFilter').value : null;
  const rawInput = explicitSymbol || (
    stockSearchLayout === 'UNIFIED'
      ? document.getElementById('stockUnifiedInput').value
      : document.getElementById('stockCountryInput').value
  );
  const symbol = normalizeStockSymbol(rawInput, stockSearchLayout === 'BY_COUNTRY' ? cFilter : null);
  const seq = ++stockQuerySeq;

  if (stockQuoteCache.has(symbol.toUpperCase())) {{
    currentStockData = stockQuoteCache.get(symbol.toUpperCase());
    renderStockView();
    return;
  }}

  document.getElementById('analysisTitle').innerText = `【模式八：全球個股查詢】正在高速連線抓取 ${{symbol}}...`;
  document.getElementById('analysisText').innerHTML = `正在同步向交易所官方與全球報價端點查詢 <b>${{symbol}}</b> 的盤中／收盤股價、本益比 (PE) 與 EPS...`;

  const data = await fetchLiveStockQuote(symbol);
  if (seq !== stockQuerySeq) return;
  currentStockData = data;
  renderStockView();
}}

function renderStockView() {{
  if (!currentStockData) {{
    executeStockSearch('2330.TW');
    return;
  }}
  const d = currentStockData;
  const epsStr = (d.eps !== null && Number.isFinite(d.eps)) ? `${{d.eps.toFixed(2)}} ${{d.currency}}` : '暫無資料';
  const peStr = (d.pe !== null && Number.isFinite(d.pe)) ? `${{d.pe.toFixed(2)}} 倍` : '虧損或不適用';
  const pbStr = (d.pb !== null && Number.isFinite(d.pb)) ? `${{d.pb.toFixed(2)}} 倍` : '-';
  const divStr = (d.divYield !== null && Number.isFinite(d.divYield)) ? `${{d.divYield.toFixed(2)}}%` : '-';
  const priceDisplay = d.price > 0 ? `${{d.price.toLocaleString(undefined, {{minimumFractionDigits:2, maximumFractionDigits:2}})}} <span style="font-size:13px;">${{d.currency}}</span>` : `查無即時價 (${{d.currency}})`;
  const stateBadge = d.isIntraday
    ? `<span class="badge badge-danger">● 盤中即時交易中</span>`
    : `<span class="badge badge-info">■ 已收盤（顯示最新收盤價）</span>`;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card">
      <div class="kpi-title">${{d.name}} (${{d.symbol}}) — ${{d.priceLabel}}</div>
      <div class="kpi-val" style="color:${{twColor(d.chgPt)}}">${{priceDisplay}}</div>
      <div class="kpi-sub">漲跌：<span class="${{twClass(d.chgPt)}}">${{fmtSigned(d.chgPt, 2)}} (${{fmtSigned(d.chgPct, 2, '%')}})</span></div>
    </div>
    <div class="kpi-card">
      <div class="kpi-title">交易狀態與當日區間</div>
      <div class="kpi-val" style="font-size:16px;">${{stateBadge}}</div>
      <div class="kpi-sub">開盤 ${{d.open.toFixed(2)}} ｜ 高 ${{d.high.toFixed(2)}} / 低 ${{d.low.toFixed(2)}}</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-title">每股盈餘 (EPS) 與本益比 (PE)</div>
      <div class="kpi-val" style="font-size:20px;">EPS: ${{epsStr}}</div>
      <div class="kpi-sub">本益比 (PE)：<strong>${{peStr}}</strong> ｜ PB：${{pbStr}}</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-title">公司產業類別與總市值</div>
      <div class="kpi-val" style="font-size:17px;">${{d.sector}}</div>
      <div class="kpi-sub">市值：${{d.mktCap}} ｜ 殖利率：${{divStr}}</div>
    </div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式八：${{d.name}} (${{d.symbol}}) 公司基礎資訊、產業類別與財務估值報告】`;
  document.getElementById('analysisText').innerHTML = `
    <strong>1. 報價狀態與行情判定：</strong>目前為「<b>${{d.priceLabel}}</b>」（${{d.isIntraday ? '該市場目前處於盤中交易時段，自動切換為即時報價' : '該市場目前非盤中時段，自動顯示最新收盤價'}}），最新價格 <b>${{d.price.toFixed(2)}} ${{d.currency}}</b>，較前收（${{d.prevClose.toFixed(2)}}）變動 <b class="${{twClass(d.chgPt)}}">${{fmtSigned(d.chgPt, 2)}} (${{fmtSigned(d.chgPct, 2, '%')}})</b>。<br>
    <strong>2. 公司產業類別與基礎資訊：</strong>掛牌於 <b>${{d.exchange}}</b>，所屬產業為「<b>${{d.sector}} — ${{d.industry}}</b>」，總市值約 <b>${{d.mktCap}}</b>。企業簡介：${{d.summary}}<br>
    <strong>3. 核心財務與估值指標：</strong>近四季每股盈餘（EPS）為 <b>${{epsStr}}</b>，本益比（Trailing PE）為 <b>${{peStr}}</b>${{d.forwardPe ? `（預估 Forward PE：<b>${{d.forwardPe.toFixed(2)}} 倍</b>）` : ''}}，股價淨值比（P/B）為 <b>${{pbStr}}</b>，股息殖利率約 <b>${{divStr}}</b>。（資料來源：${{d.sourceTag}}）
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = `${{d.name}} (${{d.symbol}}) 詳細財務與基本面總表（含同場熱門標的對照）`;
  document.getElementById('tableHead').innerHTML = `<tr><th>公司代號與名稱</th><th>掛牌交易所</th><th>產業類別</th><th>EPS</th><th>本益比 (PE)</th><th>股價淨值比 (PB)</th><th>殖利率</th></tr>`;

  const peers = STOCK_DIRECTORY.filter(x => x.symbol !== d.symbol).slice(0, 6);
  const currentRow = `<tr class="highlight-tw">
    <td><strong>${{d.symbol}} ${{d.name}}</strong></td>
    <td style="text-align:left;">${{d.exchange}}</td>
    <td style="text-align:left;">${{d.sector}} / ${{d.industry}}</td>
    <td><strong>${{epsStr}}</strong></td>
    <td><strong>${{peStr}}</strong></td>
    <td>${{pbStr}}</td>
    <td>${{divStr}}</td>
  </tr>`;
  const peerRows = peers.map(p => `<tr>
    <td><a href="javascript:void(0)" onclick="quickPickStock('${{p.symbol}}')" style="color:#1d4ed8; font-weight:bold; text-decoration:none;">${{p.symbol}} ${{p.name}}</a></td>
    <td style="text-align:left;">${{p.exchange}}</td>
    <td style="text-align:left;">${{p.sector}}</td>
    <td>${{p.eps.toFixed(2)}} ${{p.currency}}</td>
    <td>${{p.pe.toFixed(2)}} 倍</td>
    <td>${{p.pb.toFixed(2)}} 倍</td>
    <td>${{p.divYield.toFixed(2)}}%</td>
  </tr>`).join('');
  document.getElementById('tableBody').innerHTML = currentRow + peerRows;

  document.getElementById('chart1Title').innerText = `${{d.name}} (${{d.symbol}}) 近期日線收盤／即時價格走勢 (${{d.currency}})`;
  document.getElementById('chart2Title').innerText = `${{d.name}} 與跨國代表龍頭本益比 (PE) 對比 (倍)`;
  document.getElementById('chart3Title').innerText = `${{d.name}} 與跨國代表龍頭股息殖利率對比 (%)`;

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  if (chart3Instance) chart3Instance.destroy();

  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{
      labels: d.dates,
      datasets: [{{
        label: `${{d.symbol}} 價格 (${{d.currency}})`,
        data: d.closes,
        borderColor: twColor(d.chgPt),
        backgroundColor: 'rgba(29, 78, 216, 0.12)',
        borderWidth: 2.2,
        fill: true,
        tension: 0.25
      }}]
    }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});

  const comparePeers = [
    {{ label: d.symbol, pe: d.pe || 0, div: d.divYield || 0 }},
    ...peers.slice(0, 5).map(p => ({{ label: p.symbol, pe: p.pe, div: p.divYield }}))
  ];

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{
      labels: comparePeers.map(x => x.label),
      datasets: [{{
        label: '本益比 PE (倍)',
        data: comparePeers.map(x => x.pe),
        backgroundColor: comparePeers.map((x, idx) => idx === 0 ? '#dc2626' : '#0ea5e9')
      }}]
    }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});

  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{
      labels: comparePeers.map(x => x.label),
      datasets: [{{
        label: '股息殖利率 (%)',
        data: comparePeers.map(x => x.div),
        backgroundColor: comparePeers.map((x, idx) => idx === 0 ? '#1d4ed8' : '#16a34a')
      }}]
    }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
}}

function handleCountryChange(countryKey) {{
  selectedCountryKey = countryKey || 'Taiwan_TAIEX';
  ['selectCountry', 'dailySelectCountry', 'macroSelectCountry', 'sectorSelectCountry'].forEach(id => {{
    const el = document.getElementById(id);
    if (el) el.value = selectedCountryKey;
  }});
  refreshDashboard();
}}

function getVisibleCompareKeys() {{
  const activeExtra = extraExpandedInCompare
    ? EXTRA_KEYS.filter(k => extraPickedKeys.includes(k) || compareSelectedKeys.includes(k))
    : [];
  return [...CORE_KEYS, ...activeExtra];
}}

function renderCompareCheckboxes() {{
  const box = document.getElementById('compareCheckboxes');
  if (!box) return;
  const visibleKeys = getVisibleCompareKeys();
  box.innerHTML = visibleKeys.map(k => {{
    const checked = compareSelectedKeys.includes(k) ? 'checked' : '';
    const extraCls = EXTRA_KEYS.includes(k) ? 'chk-pill-extra' : '';
    return `<label class="chk-pill ${{extraCls}}"><input type="checkbox" value="${{k}}" ${{checked}} onchange="toggleCompareCountry('${{k}}', this.checked)"> ${{MODELS.countries[k].name}}</label>`;
  }}).join('');
  const tBtn = document.getElementById('btnToggleExtraInCompareText');
  if (tBtn) {{
    tBtn.innerText = extraExpandedInCompare ? '收合非常駐高關聯國家' : '＋ 擴充其他高關聯國家';
  }}
}}

function toggleExtraInCompare() {{
  extraExpandedInCompare = !extraExpandedInCompare;
  if (!extraExpandedInCompare) {{
    compareSelectedKeys = compareSelectedKeys.filter(k => !EXTRA_KEYS.includes(k));
    if (compareSelectedKeys.length === 0) compareSelectedKeys = ['Taiwan_TAIEX', 'China_CSI300'];
  }}
  renderCompareCheckboxes();
  refreshDashboard();
}}

function renderExtraCheckboxes() {{
  const box = document.getElementById('extraCheckboxes');
  if (!box) return;
  box.innerHTML = EXTRA_KEYS.map(k => {{
    const checked = extraPickedKeys.includes(k) ? 'checked' : '';
    const m = MODELS.countries[k];
    return `<label class="chk-pill chk-pill-extra"><input type="checkbox" value="${{k}}" ${{checked}} onchange="toggleExtraPicked('${{k}}', this.checked)"> ${{m.name}}（關聯約 ${{(m.corr_est*100).toFixed(0)}}%）</label>`;
  }}).join('');
}}

function toggleExtraPicked(key, isChecked) {{
  if (isChecked) {{
    if (!extraPickedKeys.includes(key)) extraPickedKeys.push(key);
  }} else {{
    extraPickedKeys = extraPickedKeys.filter(k => k !== key);
  }}
  refreshDashboard();
}}

function applyExtraToModeSix() {{
  extraExpandedInCompare = true;
  extraPickedKeys.forEach(k => {{
    if (!compareSelectedKeys.includes(k)) compareSelectedKeys.push(k);
  }});
  if (extraPickedKeys.length > 0) {{
    selectedCountryKey = extraPickedKeys[extraPickedKeys.length - 1];
  }}
  renderCompareCheckboxes();
  setScope('COMPARE');
}}

function clearExtraFromModeSix() {{
  extraExpandedInCompare = false;
  extraPickedKeys = [];
  compareSelectedKeys = compareSelectedKeys.filter(k => !EXTRA_KEYS.includes(k));
  if (compareSelectedKeys.length === 0) compareSelectedKeys = ['Taiwan_TAIEX', 'China_CSI300'];
  renderCompareCheckboxes();
  renderExtraCheckboxes();
  refreshDashboard();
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
  syncLatestBuildState();
  document.getElementById('hdrUpdateTime').innerText = DAILY.update_timestamp;
  document.getElementById('hdrTradeDate').innerText = DAILY.latest_trade_date;
  ensurePendingStart();
  updateReleaseButtonAppearance();

  ['selectCountry', 'dailySelectCountry', 'macroSelectCountry', 'sectorSelectCountry'].forEach(id => {{
    const sel = document.getElementById(id);
    if (!sel) return;
    ALL_KEYS.forEach(k => {{
      const opt = document.createElement('option');
      opt.value = k;
      opt.innerText = MODELS.countries[k].name;
      sel.appendChild(opt);
    }});
  }});
  renderCompareCheckboxes();
  renderExtraCheckboxes();
  renderStockQuickChips();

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
  if (!['DAILY', 'MACRO', 'SECTOR', 'COMPARE', 'EXTRA', 'STOCK'].includes(currentScope)) refreshDashboard();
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
  document.getElementById('btnScopeExtra').classList.toggle('active-extra', scope === 'EXTRA');
  document.getElementById('btnScopeStock').classList.toggle('active-stock', scope === 'STOCK');

  const isDaily = (scope === 'DAILY');
  const isMacro = (scope === 'MACRO');
  const isSector = (scope === 'SECTOR');
  const isCompare = (scope === 'COMPARE');
  const isExtra = (scope === 'EXTRA');
  const isStock = (scope === 'STOCK');
  const hideSubControls = isDaily || isMacro || isSector || isCompare || isExtra || isStock;

  document.getElementById('dailyLiveRow').classList.toggle('hidden', !isDaily);
  document.getElementById('macroRow').classList.toggle('hidden', !isMacro);
  document.getElementById('sectorRow').classList.toggle('hidden', !isSector);
  document.getElementById('compareRow').classList.toggle('hidden', !isCompare);
  document.getElementById('extraRow').classList.toggle('hidden', !isExtra);
  document.getElementById('stockRow').classList.toggle('hidden', !isStock);
  document.getElementById('aiSmartCompareCard').classList.toggle('hidden', !isCompare);
  document.getElementById('subFuncGroup').classList.toggle('hidden', hideSubControls);
  document.getElementById('singleCountryRow').classList.toggle('hidden', hideSubControls);

  const labelEl = document.getElementById('countrySelectLabel');
  if (labelEl) {{
    labelEl.innerText = (scope === 'SINGLE')
      ? '選擇指定分析國家 / 指數（同步顯示最新收盤）'
      : '選擇焦點顯示國家 / 指數（同步顯示最新收盤）';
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
  if (!['DAILY', 'MACRO', 'SECTOR', 'COMPARE', 'EXTRA', 'STOCK'].includes(currentScope)) {{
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
  else if (currentScope === 'EXTRA') renderExtraCorrView();
  else if (currentScope === 'STOCK') renderStockView();
  else if (currentFunc === 'PREDICT') renderPredictView();
  else renderHistoryView();
}}

function renderExtraCorrView() {{
  const picked = extraPickedKeys.length > 0 ? extraPickedKeys : ['Korea_KOSPI'];
  const leadK = picked[picked.length - 1];
  const cur = DAILY.markets[leadK] || DAILY.markets['Korea_KOSPI'];
  const avgCorr = picked.reduce((s, k) => s + (cur.corr_est || 0.7), 0) / picked.length;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">${{cur.name}} 最新收盤指數</div><div class="kpi-val">${{cur.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">最新日：${{cur.latest_date}} | 單日：<span class="${{twClass(cur.day_chg_pct)}}">${{fmtSigned(cur.day_chg_pct, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">與既有市場關聯程度</div><div class="kpi-val">${{(avgCorr*100).toFixed(0)}}%</div><div class="kpi-sub">${{cur.corr_ref}}</div></div>
    <div class="kpi-card"><div class="kpi-title">已勾選擴充市場數</div><div class="kpi-val">${{picked.length}} 國</div><div class="kpi-sub">可一鍵帶入模式六對比</div></div>
    <div class="kpi-card"><div class="kpi-title">景氣循環階段</div><div class="kpi-val" style="font-size:17px;">${{cur.cycle_phase}}</div><div class="kpi-sub">${{cur.signal}}</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式七：高關聯非既有市場擴充與模式六連動】`;
  document.getElementById('analysisText').innerHTML = `
    <strong>1. 篩選規則：</strong>已排除既有台股、G7 與中港市場，篩選出與既有市場關聯性較高的代表指數（<b>${{EXTRA_KEYS.map(k => DAILY.markets[k].name).join('、')}}</b>）。<br>
    <strong>2. 非常駐連動機制：</strong>這些市場不會常駐出現在模式六勾選列；當您在此勾選並按下「<b>套用至模式六對比並前往</b>」後，才會動態加入模式六進行對比、AI 智慧對比與圖表分析。
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "高關聯非既有市場一覽表";
  document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>關聯參考</th><th>估計關聯度</th><th>最新收盤價</th><th>單日漲跌幅</th><th>傾向產業</th></tr>`;
  document.getElementById('tableBody').innerHTML = EXTRA_KEYS.map(k => {{
    const m = DAILY.markets[k];
    return `<tr class="${{picked.includes(k)?'highlight-tw':''}}">
      <td>${{m.name}}</td>
      <td style="text-align:left;">${{m.corr_ref}}</td>
      <td><strong>${{(m.corr_est*100).toFixed(0)}}%</strong></td>
      <td><strong>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td class="${{twClass(m.day_chg_pct)}}">${{fmtSigned(m.day_chg_pct, 2, '%')}}</td>
      <td style="text-align:left;">${{m.favored_sectors}}</td>
    </tr>`;
  }}).join('');

  document.getElementById('chart1Title').innerText = "非既有高關聯市場估計關聯度 (%)";
  document.getElementById('chart2Title').innerText = "非既有高關聯市場最新單日漲跌幅 (%) [漲紅／跌綠]";
  document.getElementById('chart3Title').innerText = `${{cur.name}} 產業結構佔比 (%)`;
  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  if (chart3Instance) chart3Instance.destroy();

  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'bar',
    data: {{ labels: EXTRA_KEYS.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '估計關聯度 (%)', data: EXTRA_KEYS.map(k => +(DAILY.markets[k].corr_est * 100).toFixed(0)), backgroundColor: '#d97706' }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{ labels: EXTRA_KEYS.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '單日漲跌幅 (%)', data: EXTRA_KEYS.map(k => DAILY.markets[k].day_chg_pct), backgroundColor: EXTRA_KEYS.map(k => twColor(DAILY.markets[k].day_chg_pct)) }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});

  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{ labels: MODELS.sector_labels, datasets: [{{ label: '產業佔比 (%)', data: cur.sector_share, backgroundColor: ['#0284c7', '#1d4ed8', '#d97706', '#16a34a', '#7c3aed'] }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
}}

function renderCompareAndOutlookView() {{
  renderCompareCheckboxes();
  const visibleKeys = getVisibleCompareKeys();
  const activeKeys = compareSelectedKeys.filter(k => visibleKeys.includes(k));
  const finalKeys = activeKeys.length > 0 ? activeKeys : ['Taiwan_TAIEX'];
  const labels = MODELS.sector_labels || ['科技／AI／半導體', '金融／保險／高息', '能源／原物料／工業', '消費／醫藥／內需', '公用事業／防禦'];

  if (finalKeys.length === 1) {{
    const k = finalKeys[0];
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

    document.getElementById('analysisTitle').innerText = `【模式六：${{cur.name}} 單國產業佔比與前瞻詳細解析】`;
    const shareListHtml = labels.map((lb, i) => `<li><b>${{lb}}</b>：約 <b>${{shares[i]}}%</b></li>`).join('');
    document.getElementById('analysisText').innerHTML = `
      <strong>1. 股市產業結構與佔比分布（${{cur.name}}）：</strong>
      <ul style="margin:6px 0 10px 20px;">${{shareListHtml}}</ul>
      <strong>2. 市場前瞻與關鍵變數：</strong>${{cur.outlook}}<br>
      <strong>3. 景氣循環與目前盤勢訊號：</strong>目前處於「<b>${{cur.cycle_phase}}</b>」，最新訊號為「<b>${{cur.signal}}</b>」，模型推估後續報酬 <b class="${{twClass(cur.pred_ret_pct)}}">${{fmtSigned(cur.pred_ret_pct, 2, '%')}}</b>、熊市機率 <b>${{cur.bear_prob_pct.toFixed(1)}}%</b>。
    `;

    document.getElementById('aiSmartCompareTitle').innerText = `AI 智慧對比（單國深度解析）：${{cur.name}}`;
    document.getElementById('aiSmartCompareText').innerHTML = `
      <strong>• 優勢亮點：</strong>${{cur.strengths}}<br>
      <strong>• 潛在劣勢與風險：</strong>${{cur.weaknesses}}<br>
      <strong>• 未來發展趨勢：</strong>${{cur.cycle_future}}（${{cur.ai_trend_note}}）<br>
      <strong>• AI 推薦走向：</strong><b>${{cur.ai_recommendation}}</b>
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
    document.getElementById('chart3Title').innerText = `${{cur.name}} 近 30 日單日漲跌幅 (%) [漲紅／跌綠]`;
    if (chart1Instance) chart1Instance.destroy();
    if (chart2Instance) chart2Instance.destroy();
    if (chart3Instance) chart3Instance.destroy();

    chart1Instance = new Chart(document.getElementById('chart1'), {{
      type: 'bar',
      data: {{ labels: labels, datasets: [{{ label: '產業佔比 (%)', data: shares, backgroundColor: ['#0284c7', '#1d4ed8', '#d97706', '#16a34a', '#7c3aed'] }}] }},
      options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
    }});

    const c30 = cur.recent_close.slice(-30);
    chart2Instance = new Chart(document.getElementById('chart2'), {{
      type: 'line',
      data: {{ labels: DAILY.recent_dates.slice(-30), datasets: [{{ label: '收盤指數', data: c30, borderColor: twColor(cur.day_chg_pct), backgroundColor: 'rgba(27,54,93,0.12)', borderWidth: 2, fill: true, tension: 0.25 }}] }},
      options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
    }});

    const ret30 = c30.map((v, i) => i === 0 ? cur.day_chg_pct : +(((v - c30[i - 1]) / (c30[i - 1] || 1)) * 100).toFixed(2));
    chart3Instance = new Chart(document.getElementById('chart3'), {{
      type: 'bar',
      data: {{ labels: DAILY.recent_dates.slice(-30), datasets: [{{ label: '日漲跌幅 (%)', data: ret30, backgroundColor: ret30.map(v => twColor(v)) }}] }},
      options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
    }});
    return;
  }}

  const overlapSectors = labels.filter(lb => finalKeys.every(k => (DAILY.markets[k].core_sectors || []).includes(lb)));
  const nameListStr = finalKeys.map(k => `<b>${{DAILY.markets[k].name}}</b>`).join('、');
  const avgChg = finalKeys.reduce((s, k) => s + DAILY.markets[k].day_chg_pct, 0) / finalKeys.length;
  const avgBear = finalKeys.reduce((s, k) => s + DAILY.markets[k].bear_prob_pct, 0) / finalKeys.length;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">對比市場數量</div><div class="kpi-val">${{finalKeys.length}} 國</div><div class="kpi-sub">${{finalKeys.map(k => DAILY.markets[k].name.split(' ')[0]).join(' vs ')}}</div></div>
    <div class="kpi-card"><div class="kpi-title">重合核心產業數</div><div class="kpi-val">${{overlapSectors.length}} 項</div><div class="kpi-sub">${{overlapSectors.length > 0 ? overlapSectors.join('、') : '無完全重合板塊'}}</div></div>
    <div class="kpi-card"><div class="kpi-title">對比市場平均單日漲跌</div><div class="kpi-val" style="color:${{twColor(avgChg)}}">${{fmtSigned(avgChg, 2, '%')}}</div><div class="kpi-sub">平均熊市機率：${{avgBear.toFixed(1)}}%</div></div>
    <div class="kpi-card"><div class="kpi-title">最新焦點市場收盤</div><div class="kpi-val">${{DAILY.markets[finalKeys[finalKeys.length - 1]].close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">${{DAILY.markets[finalKeys[finalKeys.length - 1]].name}}</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式六：跨國多選詳細對比分析】已選 ${{finalKeys.length}} 個市場`;

  const overlapHtml = overlapSectors.length > 0
    ? `<div style="margin-top:10px; padding:12px; background:#f0fdfa; border-radius:8px; border:1px solid #99f6e4;">
        <strong>主要產業趨勢重合（${{overlapSectors.join('、')}}）：</strong>
        <ul style="margin:6px 0 0 20px;">${{finalKeys.map(k => `<li><b>${{DAILY.markets[k].name}}</b>（景氣：${{DAILY.markets[k].cycle_phase}}）— 優勢：${{DAILY.markets[k].strengths}} ｜ 劣勢：${{DAILY.markets[k].weaknesses}}</li>`).join('')}}</ul>
      </div>`
    : `<div style="margin-top:10px; padding:12px; background:#fffbeb; border-radius:8px; border:1px solid #fde68a;">
        <strong>主要產業趨勢差異較大：</strong>所選 ${{nameListStr}} 在核心主導產業上無完全重合板塊，具備跨產業分散配置互補效果。
      </div>`;

  const eachSummary = finalKeys.map(k => {{
    const m = DAILY.markets[k];
    return `<li><b>${{m.name}}</b>${{m.is_extra ? ' [非常駐擴充]' : ''}}：最新收盤 <b>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b>（單日 <span class="${{twClass(m.day_chg_pct)}}">${{fmtSigned(m.day_chg_pct, 2, '%')}}</span>），景氣階段「<b>${{m.cycle_phase}}</b>」，目前傾向 <b>${{m.favored_sectors}}</b>。${{m.outlook}}</li>`;
  }}).join('');

  document.getElementById('analysisText').innerHTML = `
    <strong>1. 選定市場最新表現、景氣定位與產業前瞻：</strong><ul style="margin:6px 0 10px 20px;">${{eachSummary}}</ul>
    <strong>2. 產業趨勢重合與雙方／多方優劣勢解析：</strong>${{overlapHtml}}
  `;

  const aiCompareItems = finalKeys.map(k => {{
    const m = DAILY.markets[k];
    return `<li style="margin-bottom:8px;">
      <b>${{m.name}}</b><br>
      • <b>優劣勢：</b>優勢在於「${{m.strengths}}」；劣勢在於「${{m.weaknesses}}」。<br>
      • <b>未來發展趨勢：</b>${{m.cycle_future}} ${{m.ai_trend_note}}<br>
      • <b>推薦走向：</b>${{m.ai_recommendation}}
    </li>`;
  }}).join('');

  const topMarket = [...finalKeys].sort((a, b) => DAILY.markets[b].day_chg_pct - DAILY.markets[a].day_chg_pct)[0];
  document.getElementById('aiSmartCompareTitle').innerText = `AI 智慧對比：${{finalKeys.map(k => DAILY.markets[k].name.split(' ')[0]).join(' vs ')}} 深度比較與建議`;
  document.getElementById('aiSmartCompareText').innerHTML = `
    <div style="margin-bottom:10px;">
      <strong>綜合比較結論：</strong>在本次選取的 ${{finalKeys.length}} 個市場中，短期單日表現相對居前為 <b>${{DAILY.markets[topMarket].name}}</b>（<span class="${{twClass(DAILY.markets[topMarket].day_chg_pct)}}">${{fmtSigned(DAILY.markets[topMarket].day_chg_pct, 2, '%')}}</span>）；${{overlapSectors.length > 0 ? `各市場在「<b>${{overlapSectors.join('、')}}</b>」存在趨勢重合，建議依估值、政策與匯率／利率敏感度做差異化配置。` : '各市場主導產業互補性高，適合採跨板塊分散配置降低單一產業波動。'}}
    </div>
    <ul style="margin:0; padding-left:18px;">${{aiCompareItems}}</ul>
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "選定國家跨國對比總表（漲紅／跌綠）";
  document.getElementById('tableHead').innerHTML = `<tr><th>國家 / 市場</th><th>最新收盤價</th><th>單日漲跌幅</th><th>景氣階段</th><th>最新 GDP</th><th>AI 推薦走向</th></tr>`;
  document.getElementById('tableBody').innerHTML = finalKeys.map(k => {{
    const m = DAILY.markets[k];
    const g = MACRO.gdp[k];
    return `<tr class="${{k===selectedCountryKey?'highlight-tw':''}}">
      <td>${{m.name}}</td>
      <td><strong>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td class="${{twClass(m.day_chg_pct)}}">${{fmtSigned(m.day_chg_pct, 2, '%')}}</td>
      <td style="text-align:left;">${{m.cycle_phase}}</td>
      <td class="${{twClass(g.latest_rate)}}">${{fmtSigned(g.latest_rate, 2, '%')}}</td>
      <td style="text-align:left; font-size:12px;">${{m.ai_recommendation}}</td>
    </tr>`;
  }}).join('');

  document.getElementById('chart1Title').innerText = "選定國家產業結構佔比對比 (%)";
  document.getElementById('chart2Title').innerText = "選定國家最新單日漲跌幅對比 (%) [漲紅／跌綠]";
  document.getElementById('chart3Title').innerText = "選定國家熊市風險機率與 GDP 成長率對比 (%)";
  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  if (chart3Instance) chart3Instance.destroy();

  const palette = ['#0284c7', '#7c3aed', '#d97706', '#0f766e', '#be123c', '#334155', '#2563eb', '#4f46e5', '#059669', '#b45309', '#e11d48', '#0891b2', '#65a30d', '#9333ea'];
  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'bar',
    data: {{ labels: labels, datasets: finalKeys.map((k, idx) => ({{ label: DAILY.markets[k].name.split(' ')[0], data: DAILY.markets[k].sector_share, backgroundColor: palette[idx % palette.length] }})) }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{ labels: finalKeys.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '單日漲跌幅 (%)', data: finalKeys.map(k => DAILY.markets[k].day_chg_pct), backgroundColor: finalKeys.map(k => twColor(DAILY.markets[k].day_chg_pct)) }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});

  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{ labels: finalKeys.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '熊市預警機率 (%)', data: finalKeys.map(k => DAILY.markets[k].bear_prob_pct), backgroundColor: '#64748b' }}, {{ label: '最新 GDP 成長率 (%)', data: finalKeys.map(k => MACRO.gdp[k].latest_rate), backgroundColor: finalKeys.map(k => twColor(MACRO.gdp[k].latest_rate)) }}] }},
    options: {{ responsive: true }}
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
  document.getElementById('tableTitle').innerText = "市場當日開收變動、較昨日變動與目前傾向產業總表";
  document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>開盤價</th><th>最新收盤價</th><th>開收變動</th><th>較昨日變動</th><th>目前較傾向產業</th></tr>`;
  document.getElementById('tableBody').innerHTML = CORE_KEYS.map(k => {{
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
  document.getElementById('chart3Title').innerText = "核心市場單日漲跌幅對比 (%) [漲紅／跌綠]";

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  if (chart3Instance) chart3Instance.destroy();

  const d30 = DAILY.recent_dates.slice(-30);
  const c30 = cur.recent_close.slice(-30);
  const o30 = cur.recent_open.slice(-30);
  const prev30 = c30.map((v, idx) => idx === 0 ? cur.prev_close : c30[idx - 1]);

  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{ labels: d30, datasets: [{{ label: '當日收盤價', data: c30, borderColor: '#1b365d', backgroundColor: 'rgba(27,54,93,0.12)', borderWidth: 2.2, fill: true, tension: 0.2 }}, {{ label: '當日開盤價', data: o30, borderColor: '#0ea5e9', borderWidth: 1.8, fill: false, tension: 0.2 }}, {{ label: '前一日收盤價', data: prev30, borderColor: '#f59e0b', borderDash: [4, 4], borderWidth: 1.5, fill: false, tension: 0.2 }}] }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{ labels: labels, datasets: [{{ label: '傾向配置權重 (%)', data: w, backgroundColor: ['#0284c7', '#1d4ed8', '#d97706', '#16a34a', '#7c3aed'] }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});

  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{ labels: CORE_KEYS.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '單日漲跌幅 (%)', data: CORE_KEYS.map(k => DAILY.markets[k].day_chg_pct), backgroundColor: CORE_KEYS.map(k => twColor(DAILY.markets[k].day_chg_pct)) }}] }},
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
  document.getElementById('tableBody').innerHTML = CORE_KEYS.map(k => {{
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
  document.getElementById('chart2Title').innerText = "動態巴菲特指數對比 (%) [紅線為 150% 高估警戒]";
  document.getElementById('chart3Title').innerText = `《經濟學人》大麥克指數隱含匯率高估 / 低估幅度 (%) [資料期別: ${{selMacroBm.date}}]`;

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  if (chart3Instance) chart3Instance.destroy();

  const histYears = Object.keys(selMacroGdpChart.history);
  const histVals = Object.values(selMacroGdpChart.history);
  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{ labels: histYears, datasets: [{{ label: `${{selMacroName}} 實質 GDP 年增率 (%)`, data: histVals, borderColor: '#6d28d9', backgroundColor: 'rgba(109, 40, 217, 0.14)', borderWidth: 2.5, fill: true, tension: 0.25 }}] }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{ labels: CORE_KEYS.map(k => MODELS.countries[k].name.split(' ')[0]), datasets: [{{ label: '巴菲特指數 (總市值/GDP %)', data: CORE_KEYS.map(k => MACRO.buffett[k].ratio), backgroundColor: CORE_KEYS.map(k => MACRO.buffett[k].ratio >= 150 ? COLOR_UP : (MACRO.buffett[k].ratio >= 115 ? '#f59e0b' : COLOR_DOWN)) }}, {{ label: '150% 歷史高估警戒線', data: CORE_KEYS.map(() => 150), type: 'line', borderColor: '#1e293b', borderDash: [5, 5], borderWidth: 1.5, pointRadius: 0 }}] }},
    options: {{ responsive: true }}
  }});

  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{ labels: CORE_KEYS.map(k => MODELS.countries[k].name.split(' ')[0]), datasets: [{{ label: '相對於美元之匯率高估(+) / 低估(-) 百分比 (%)', data: CORE_KEYS.map(k => MACRO.big_mac[k].usd_raw), backgroundColor: CORE_KEYS.map(k => twColor(MACRO.big_mac[k].usd_raw)) }}] }},
    options: {{ responsive: true }}
  }});
}}

function renderDailyLiveView() {{
  const selDailyK = selectedCountryKey || 'Taiwan_TAIEX';
  const cur = DAILY.markets[selDailyK] || DAILY.markets['Taiwan_TAIEX'];
  const avgBear = CORE_KEYS.reduce((s, k) => s + DAILY.markets[k].bear_prob_pct, 0) / CORE_KEYS.length;

  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi-card"><div class="kpi-title">${{cur.name}} 最新股市收盤指數 (收盤${{cur.close_cst}})</div><div class="kpi-val">${{cur.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">開盤：${{cur.open.toLocaleString(undefined, {{minimumFractionDigits:2}})}} | 單日：<span class="${{twClass(cur.day_chg_pct)}}">${{fmtSigned(cur.day_chg_pct, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">目前所處景氣循環階段</div><div class="kpi-val" style="font-size:17px; line-height:1.35;">${{cur.cycle_phase}}</div><div class="kpi-sub">最新 GDP：<span class="${{twClass(MACRO.gdp[selDailyK].latest_rate)}}">${{fmtSigned(MACRO.gdp[selDailyK].latest_rate, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">${{cur.name}} 自動推測目標點位</div><div class="kpi-val">${{cur.target_pt.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</div><div class="kpi-sub">推估報酬：<span class="${{twClass(cur.pred_ret_pct)}}">${{fmtSigned(cur.pred_ret_pct, 2, '%')}}</span></div></div>
    <div class="kpi-card"><div class="kpi-title">十大市場平均熊市機率</div><div class="kpi-val" style="color:${{avgBear>=50?COLOR_UP:COLOR_FLAT}}">${{avgBear.toFixed(1)}}%</div><div class="kpi-sub">WTI $${{DAILY.live_wti.toFixed(2)}} | OVX ${{DAILY.live_ovx.toFixed(2)}}</div></div>
  `;

  document.getElementById('analysisTitle').innerText = `【模式三：分時段盤後自動推估與景氣循環研判】最近排程：${{DAILY.update_timestamp}}`;
  document.getElementById('analysisText').innerHTML = `
    <strong>【分時段抓取運作機制】</strong>本系統依據各地交易所實際收盤時間分批自動更新（<strong>台股 13:45、日股 14:45、中股 15:15、港股 16:15、歐股 01:15、美加原油 05:20</strong>），確保各國數據皆為真實收盤後的第一手數值。<br>
    <strong>【景氣循環位置與樣貌（${{cur.name}}）】</strong>目前處於「<b>${{cur.cycle_phase}}</b>」——${{cur.cycle_profile}}<br>
    <strong>【未來可能趨勢與模型推論】</strong>${{cur.cycle_future}} 模型自動推測後續目標點位為 <b>${{cur.target_pt.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</b> 點（預期報酬 <b class="${{twClass(cur.pred_ret_pct)}}">${{fmtSigned(cur.pred_ret_pct, 2, '%')}}</b>），熊市風險機率 <b>${{cur.bear_prob_pct.toFixed(1)}}%</b>（<b>${{cur.signal}}</b>）。
  `;

  document.getElementById('allCountriesTableCard').classList.remove('hidden');
  document.getElementById('tableTitle').innerText = "台股、G7 與中港十大市場：開收盤、景氣循環階段與未來趨勢總表";
  document.getElementById('tableHead').innerHTML = `<tr><th>市場名稱</th><th>當日收盤價</th><th>單日漲跌</th><th>景氣循環階段</th><th>景氣樣貌與未來趨勢</th><th>熊市機率</th></tr>`;
  document.getElementById('tableBody').innerHTML = CORE_KEYS.map(k => {{
    const m = DAILY.markets[k];
    return `<tr class="${{k===selDailyK?'highlight-tw':''}}">
      <td>${{m.name}}</td>
      <td><strong>${{m.close.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td>
      <td class="${{twClass(m.day_chg_pct)}}">${{fmtSigned(m.day_chg_pct, 2, '%')}}</td>
      <td style="text-align:left;"><strong>${{m.cycle_phase}}</strong></td>
      <td style="text-align:left; font-size:12px;">${{m.cycle_future}}</td>
      <td><strong>${{m.bear_prob_pct.toFixed(1)}}%</strong></td>
    </tr>`;
  }}).join('');

  document.getElementById('chart1Title').innerText = `${{cur.name}} 近 60 個交易日開盤價 vs 收盤價走勢`;
  document.getElementById('chart2Title').innerText = "各國最新自動推測熊市風險機率 (%)";
  document.getElementById('chart3Title').innerText = "十大市場最新 GDP 成長率 (%) [漲紅／跌綠]";

  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  if (chart3Instance) chart3Instance.destroy();

  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: 'line',
    data: {{ labels: DAILY.recent_dates, datasets: [{{ label: '每日收盤價 (Close)', data: cur.recent_close, borderColor: '#1b365d', backgroundColor: 'rgba(27,54,93,0.1)', borderWidth: 2, fill: true, tension: 0.2 }}, {{ label: '每日開盤價 (Open)', data: cur.recent_open, borderColor: '#f59e0b', borderDash: [4, 4], borderWidth: 1.6, fill: false, tension: 0.2 }}] }},
    options: {{ responsive: true }}
  }});

  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: 'bar',
    data: {{ labels: CORE_KEYS.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '熊市預警機率 (%)', data: CORE_KEYS.map(k => DAILY.markets[k].bear_prob_pct), backgroundColor: CORE_KEYS.map(k => DAILY.markets[k].bear_prob_pct >= 50 ? COLOR_UP : '#0ea5e9') }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});

  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{ labels: CORE_KEYS.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '最新 GDP 成長率 (%)', data: CORE_KEYS.map(k => MACRO.gdp[k].latest_rate), backgroundColor: CORE_KEYS.map(k => twColor(MACRO.gdp[k].latest_rate)) }}] }},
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
  CORE_KEYS.forEach(c => {{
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
  const selK = CORE_KEYS.includes(selectedCountryKey) ? selectedCountryKey : 'Taiwan_TAIEX';
  const curDaily = DAILY.markets[selK] || DAILY.markets['Taiwan_TAIEX'];

  if (currentScope === 'ALL') {{
    const focusR = data.results[selK];
    const focusRetPct = focusR.predRet * 100;
    const avgProb = CORE_KEYS.reduce((acc, k) => acc + data.results[k].bearProb, 0) / CORE_KEYS.length;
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
    document.getElementById('tableBody').innerHTML = CORE_KEYS.map(k => {{
      const r = data.results[k];
      const liveC = DAILY.markets[k].close;
      const rPct = r.predRet * 100;
      return `<tr class="${{k===selK?'highlight-tw':''}}"><td>${{r.name}}</td><td><strong>${{liveC.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</strong></td><td class="${{twClass(rPct)}}">${{fmtSigned(rPct, 2, '%')}}</td><td>${{r.targetIdx.toLocaleString(undefined, {{minimumFractionDigits:2}})}}</td><td>${{r.lowBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}} ~ ${{r.highBand.toLocaleString(undefined, {{maximumFractionDigits:0}})}}</td><td><strong>${{(r.bearProb*100).toFixed(1)}}%</strong></td><td><span class="badge ${{r.badgeClass}}">${{r.signal}}</span></td></tr>`;
    }}).join('');
    renderSimpleCharts(CORE_KEYS.map(k => data.results[k].name.split(' ')[0]), CORE_KEYS.map(k => +(data.results[k].bearProb * 100).toFixed(1)), CORE_KEYS.map(k => +(data.results[k].predRet * 100).toFixed(2)), "跨國熊市預警機率 (%)", "跨國預期報酬率 (%) [漲紅／跌綠]", "bar");
    if (chart3Instance) chart3Instance.destroy();
    document.getElementById('chart3Title').innerText = "十大市場最新單日漲跌幅 (%) [漲紅／跌綠]";
    chart3Instance = new Chart(document.getElementById('chart3'), {{
      type: 'bar',
      data: {{ labels: CORE_KEYS.map(k => DAILY.markets[k].name.split(' ')[0]), datasets: [{{ label: '單日漲跌幅 (%)', data: CORE_KEYS.map(k => DAILY.markets[k].day_chg_pct), backgroundColor: CORE_KEYS.map(k => twColor(DAILY.markets[k].day_chg_pct)) }}] }},
      options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
    }});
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
    if (chart3Instance) chart3Instance.destroy();
    document.getElementById('chart3Title').innerText = `${{r.name}} 產業結構佔比 (%)`;
    chart3Instance = new Chart(document.getElementById('chart3'), {{
      type: 'bar',
      data: {{ labels: MODELS.sector_labels, datasets: [{{ label: '產業佔比 (%)', data: curDaily.sector_share, backgroundColor: ['#0284c7', '#1d4ed8', '#d97706', '#16a34a', '#7c3aed'] }}] }},
      options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
    }});
  }}
}}

function renderHistoryView() {{
  const y = document.getElementById('selYear').value; const m = document.getElementById('selMonth').value;
  const targetDate = `${{y}}-${{m}}`; const idx = HISTORY.dates.indexOf(targetDate);
  if (idx === -1) return;
  const wtiVal = HISTORY.wti[idx]; const rvVal = HISTORY.wti_rv[idx]; const ovxVal = HISTORY.ovx[idx] >= 0 ? HISTORY.ovx[idx].toFixed(2) : "尚未發布";
  const kpiDiv = document.getElementById('kpiContainer');
  const selK = CORE_KEYS.includes(selectedCountryKey) ? selectedCountryKey : 'Taiwan_TAIEX';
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
  if (chart3Instance) chart3Instance.destroy();
  const sI3 = Math.max(0, idx - 12); const eI3 = Math.min(HISTORY.dates.length, idx + 13);
  document.getElementById('chart3Title').innerText = `${{mName}} 前後一年單月報酬 (%) [漲紅／跌綠]`;
  const subR = HISTORY.ret[histK].slice(sI3, eI3);
  chart3Instance = new Chart(document.getElementById('chart3'), {{
    type: 'bar',
    data: {{ labels: HISTORY.dates.slice(sI3, eI3), datasets: [{{ label: '單月報酬 (%)', data: subR, backgroundColor: subR.map(v => twColor(v)) }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
}}

function renderSimpleCharts(labels, data1, data2, title1, title2, type) {{
  document.getElementById('chart1Title').innerText = title1;
  document.getElementById('chart2Title').innerText = title2;
  if (chart1Instance) chart1Instance.destroy();
  if (chart2Instance) chart2Instance.destroy();
  chart1Instance = new Chart(document.getElementById('chart1'), {{
    type: type,
    data: {{ labels: labels, datasets: [{{ label: title1, data: data1, backgroundColor: type === 'bar' ? data1.map(v => twColor(v)) : 'rgba(27,54,93,0.12)', borderColor: '#1b365d', borderWidth: 2, fill: type === 'line', tension: 0.25 }}] }},
    options: {{ responsive: true, plugins: {{ legend: {{ display: false }} }} }}
  }});
  chart2Instance = new Chart(document.getElementById('chart2'), {{
    type: type,
    data: {{ labels: labels, datasets: [{{ label: title2, data: data2, backgroundColor: type === 'bar' ? data2.map(v => twColor(v)) : 'rgba(14,165,233,0.15)', borderColor: '#0ea5e9', borderWidth: 2, fill: type === 'line', tension: 0.25 }}] }},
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

print(f"[{now_str} CST] 分時段更新完成！網頁與 Excel 皆已同步。")
