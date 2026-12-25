"""
總經儀表板 — 數據抓取模組 v3
M&A Hunter Macro Dashboard Data Fetcher

數據來源：
  匯率/指數/原物料/VIX — Yahoo Finance (yfinance) 批次下載
  殖利率曲線           — FRED (DGS2/DGS5/DGS10/DGS30)
  央行利率             — FRED (DFEDTARL/DFEDTARU) + FOMC/CBC 日程自動選
  Fear & Greed         — CNN API + VIX 備援
  經濟日曆             — ForexFactory JSON
  三大法人             — TWSE BFI82U

v3 更新：
  - yfinance 改批次 download()（一次 HTTP 呼叫）
  - 各區塊新增 commentary 解釋文字
  - 指數按漲跌幅排序
"""

import yfinance as yf
import requests
import pytz
from datetime import datetime, timedelta, date
import json, os, logging, re, urllib.request, time

logger = logging.getLogger(__name__)

# ============================================================
# 路徑
# ============================================================
CACHE_FILE       = os.path.join(os.path.dirname(__file__), "cache_data.json")
CALENDAR_BACKUP  = os.path.join(os.path.dirname(__file__), "calendar_backup.json")
TAIWAN_BACKUP    = os.path.join(os.path.dirname(__file__), "taiwan_backup.json")
TWVIX_HISTORY    = os.path.join(os.path.dirname(__file__), "tw_vix_history.json")
GEOPOLITICS_FILE = os.path.join(os.path.dirname(__file__), "geopolitics.json")
CACHE_TTL_HOURS  = 1
TAIPEI_TZ        = pytz.timezone("Asia/Taipei")

# ============================================================
# 數據定義
# ============================================================

# (name, ticker, decimals, mode)
# mode:
#   "dxy"        — 美元指數（不轉 TWD，直接顯示原值）
#   "usd_twd"    — USD/TWD 本體（ticker 即 TWD=X，raw 就是 USD/TWD）
#   "usd_base"   — yfinance 給 USD/X（如 CNY=X / JPY=X），轉成 X/TWD = (USD/TWD) / (USD/X)
#   "quote_base" — yfinance 給 X/USD（如 EURUSD=X），轉成 X/TWD = (X/USD) × (USD/TWD)
# 全部匯率從 TWD 視角呈現：X/TWD ↑ = X 對 TWD 升值（TWD 貶值）
FX_TICKERS = [
    ("美元指數 (DXY)",       "DX-Y.NYB", 2, "dxy"),
    ("美元 (USD/TWD)",       "TWD=X",    3, "usd_twd"),
    ("人民幣 (CNY/TWD)",     "CNY=X",    3, "usd_base"),
    ("歐元 (EUR/TWD)",       "EURUSD=X", 3, "quote_base"),
    ("英鎊 (GBP/TWD)",       "GBPUSD=X", 3, "quote_base"),
    ("瑞士法郎 (CHF/TWD)",   "CHF=X",    3, "usd_base"),
    ("日圓 (JPY/TWD)",       "JPY=X",    4, "usd_base"),
    ("韓元 (KRW/TWD)",       "KRW=X",    5, "usd_base"),
    ("澳幣 (AUD/TWD)",       "AUDUSD=X", 3, "quote_base"),
]

# 殖利率用 FRED（官方來源，精準）
YIELD_FRED_IDS = [
    ("2Y",  "DGS2"),
    ("5Y",  "DGS5"),
    ("10Y", "DGS10"),
    ("30Y", "DGS30"),
]

INDEX_TICKERS = [
    # v19：固定依地區排列（美 → 歐 → 亞 → 台），不再依漲跌排序；每檔附近 3 個月日 K
    ("標普 500 (S&P 500)",        "^GSPC",     "🇺🇸"),
    ("那斯達克 (Nasdaq)",          "^IXIC",     "🇺🇸"),
    ("費城半導體 (SOX)",           "^SOX",      "🇺🇸"),
    ("歐洲 STOXX 600 (STOXX 600)", "^STOXX",    "🇪🇺"),
    ("德國 DAX (DAX)",             "^GDAXI",    "🇩🇪"),
    ("英國富時 100 (FTSE 100)",    "^FTSE",     "🇬🇧"),
    ("日經 225 (Nikkei 225)",      "^N225",     "🇯🇵"),
    ("南韓綜合 (KOSPI)",            "^KS11",     "🇰🇷"),
    ("恆生指數 (HSI)",              "^HSI",      "🇭🇰"),
    ("上證綜合 (SSEC)",             "000001.SS", "🇨🇳"),
    ("印度 Nifty 50 (Nifty 50)",   "^NSEI",     "🇮🇳"),
    ("加權指數 (TAIEX)",            "^TWII",     "🇹🇼"),
]
# 已在「美股技術面」／「台灣股市」以大張技術面日 K 呈現者，全球指數格不再重複畫
INDEX_TECH_TICKERS = {"^GSPC", "^SOX", "^TWII"}

# (name, ticker, decimals, currency_symbol)
COMMODITY_TICKERS = [
    ("WTI 原油",   "CL=F",    2, "$"),
    ("布蘭特原油", "BZ=F",    2, "$"),
    ("天然氣",     "NG=F",    3, "$"),
    ("黃金",       "GC=F",    0, "$"),
    ("白銀",       "SI=F",    2, "$"),
    ("銅",         "HG=F",    3, "$"),
]

# 加密貨幣（CoinGecko）
CRYPTO_LIST = [
    ("BTC", "bitcoin",  0),
    ("ETH", "ethereum", 2),
]

VIX_TICKER = "^VIX"

# 2026 全年 FOMC 會議日程（結束日 / release date，源：federalreserve.gov）
FOMC_DATES_2026 = [
    date(2026, 1, 28), date(2026, 3, 18), date(2026, 4, 29),
    date(2026, 6, 17), date(2026, 7, 29), date(2026, 9, 16),
    date(2026, 10, 28), date(2026, 12, 9),
    # 2027（Fed 2026/11/12 公布修訂版：12 月場取消、改 11/16–17）
    # ⚠️ 10/26–27 是「貨幣政策策略會議」，不公布利率決議，刻意不列。
    date(2027, 1, 27), date(2027, 3, 17), date(2027, 4, 28), date(2027, 6, 9),
    date(2027, 7, 28), date(2027, 9, 15), date(2027, 11, 17),
]

# 2026 全年 ECB 理事會決策會議日程（決議日，源：ecb.europa.eu）
ECB_DATES_2026 = [
    date(2026, 1, 29), date(2026, 3, 19), date(2026, 4, 30),
    date(2026, 6, 11), date(2026, 7, 23), date(2026, 9, 10),
    date(2026, 10, 29), date(2026, 12, 17),
    # 2027（ECB 官網理事會日程，貨幣政策會議 Day 2）
    date(2027, 2, 4),  date(2027, 3, 18), date(2027, 4, 29), date(2027, 6, 10),
    date(2027, 7, 22), date(2027, 9, 9),  date(2027, 10, 28), date(2027, 12, 16),
]

# 2026 全年 BOJ 金融政策決定會合日程（結束日）
BOJ_DATES_2026 = [
    date(2026, 1, 23), date(2026, 3, 19), date(2026, 4, 28),
    date(2026, 6, 16), date(2026, 7, 31), date(2026, 9, 18),
    date(2026, 10, 30), date(2026, 12, 18),
    # 2027（日銀官網會議日程，第二天）
    date(2027, 1, 22), date(2027, 3, 18), date(2027, 4, 28), date(2027, 6, 11),
    date(2027, 7, 22), date(2027, 9, 22), date(2027, 10, 29), date(2027, 12, 17),
]

# 2026 全年 BoE MPC 會議日程（決議日，源：bankofengland.co.uk）
# ⚠️ BoE 卡片已於 2026/07/25 自儀表板移除；此日程與 _scrape_boe_* 保留供未來復用。
BOE_DATES_2026 = [
    date(2026, 2, 5),  date(2026, 3, 19), date(2026, 5, 7),
    date(2026, 6, 18), date(2026, 7, 30), date(2026, 9, 17),
    date(2026, 11, 5), date(2026, 12, 17),
]

# 2026 全年 BOK（韓國央行）金融通貨委員會「通貨政策方向決定會議」日程
# BOK 一年 8 次利率決議（1/2/4/5/7/8/10/11 月），源：bok.or.kr 年度日程公告。
# ⚠️ 官方 H1 詳細日期鎖在 HWP/PDF 附件內無法程式化擷取；此處僅列已查證日期，
#    因 _next_meeting() 只取「未來」日期，H1 缺漏不影響顯示結果。
BOK_DATES_2026 = [
    date(2026, 1, 15), date(2026, 7, 16),
    date(2026, 8, 27), date(2026, 10, 22), date(2026, 11, 26),
    # 2027（韓銀 2026/10/29 公布）
    date(2027, 1, 14), date(2027, 2, 25), date(2027, 4, 9),   date(2027, 5, 27),
    date(2027, 7, 15), date(2027, 8, 26), date(2027, 10, 15), date(2027, 11, 25),
]

# 2026 全年 CBC（台灣央行）理監事會日程
CBC_DATES_2026 = [
    date(2026, 3, 19), date(2026, 6, 18),
    date(2026, 9, 17), date(2026, 12, 17),
    # 2027（央行 2026/12/17 公布）
    date(2027, 3, 18), date(2027, 6, 17), date(2027, 9, 23), date(2027, 12, 16),
]

# ── 各央行「上次決議 + 下次預期」（手動維護，與利率釘住值同源）──────────────────
# 央行會議稀疏、決議為已知離散值，手動釘住比抓不穩 API 可靠（同 BOJ 做法）。
# 每次該央行會後（見上方各 _DATES_2026）更新對應條目：
#   last_action：升息 / 降息 / 維持   last_bps：本次變動基點（維持填 0）
#   last_date：決議日 M/D            forecast：下次會議市場預期（一句話）
# 最後更新：2026/10/26（Fed 9/16 升 25bps 至 3.75–4.00%，12-0；BOJ 12/18 升 25bps 至 1.50%，7-2；
#          CBC 12/17 升 12.5bps 至 2.125%；BOK 11/26 升 25bps 至 3.25%；PBOC 10/20 LPR 未調；ECB 9/10 升 25bps）
# ⚠️ Fed／ECB／BOJ 的 forecast 由利率期貨即時計算覆寫（fetch_fed_hike_odds／fetch_stir_odds），此處僅為抓取失敗時的備援。
# ⚠️ 若某央行已開過新會議、這裡還停在舊日期，_stale_guard() 會把卡片標成「待更新」而不是顯示舊結論。
CB_DECISION_META = {
    "聯準會 (Fed)":    {"last_action": "維持", "last_bps": 0,  "last_date": "10/28", "forecast": "期貨隱含機率暫無法取得（10/28 維持 3.75–4.00%，10-2 票，Cook／Hammack 主張升一碼）"},
    "中國央行 (PBOC)": {"last_action": "維持", "last_bps": 0,  "last_date": "10/20", "forecast": "短期無調整訊號（LPR 1 年 3.0%、5 年 3.5%；10/19 宣布研究改以隔夜逆回購為主要操作）"},
    "歐洲央行 (ECB)":  {"last_action": "升息", "last_bps": 25, "last_date": "9/10", "forecast": "數據依賴、逐次決議（中東戰事推升通膨，不預設路徑）"},
    "中央銀行 (CBC)":  {"last_action": "升息", "last_bps": 12.5,  "last_date": "12/17", "forecast": "理事一致同意升息、終結連 10 凍；2027 年 CPI 預估 2.02%，後續視通膨適時調整"},
    "日本央行 (BOJ)":  {"last_action": "升息", "last_bps": 25, "last_date": "12/18", "forecast": "期貨隱含機率暫無法取得（12/18 升至 1.50%，7-2 票）"},
    "韓國央行 (BOK)":  {"last_action": "升息", "last_bps": 25, "last_date": "11/26", "forecast": "聲明保留後續升息，時點視通膨、成長與金融穩定而定（5-2 票，2 人主張維持）"},
}

# PBOC 沒有固定會議日程；LPR 每月 20 日例行公布（遇假日順延）
# OMO（7 天逆回購）為主要政策利率，與 LPR 同步公布或央行臨時調整


# ============================================================
# 核心工具
# ============================================================

def _get_quote(ticker_symbol: str, retries: int = 2) -> dict:
    """Yahoo Finance v8 Chart API（直接 HTTP，不用 yfinance 避免 rate limit）

    修正：優先使用 meta.regularMarketPrice 當現價（避免節假日/時區造成 closes[-1] 落後）
         前收盤優先用 meta.chartPreviousClose，fallback 到 closes[-2]
    """
    import urllib.request as _urlr, urllib.parse as _urlp, time
    url = (f"https://query1.finance.yahoo.com/v8/finance/chart/"
           f"{_urlp.quote(ticker_symbol)}?interval=1d&range=1d")
    for attempt in range(retries + 1):
        try:
            req = _urlr.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with _urlr.urlopen(req, timeout=10) as r:
                d = json.loads(r.read())
            result = d["chart"]["result"][0]
            meta   = result["meta"]

            # 現價：優先用 regularMarketPrice（即時/最新），避免節假日 None 問題
            p = meta.get("regularMarketPrice")

            # 前收盤：chartPreviousClose 是最後一個完整 session 的收盤
            prev = meta.get("chartPreviousClose")

            # fallback：若 meta 欄位缺失，才回頭用 closes 陣列
            if p is None or prev is None:
                closes = result["indicators"]["quote"][0]["close"]
                closes = [x for x in closes if x is not None]
                if not closes:
                    raise ValueError("no valid closes")
                if p    is None: p    = closes[-1]
                if prev is None: prev = closes[-2] if len(closes) > 1 else closes[-1]

            chg  = p - prev
            chgp = chg / prev * 100 if prev else 0
            return {
                "price":      round(float(p),    6),
                "prev_close": round(float(prev),  6),
                "change_pct": round(float(chgp),  2),
                "market_time": meta.get("regularMarketTime"),
            }
        except Exception as e:
            logger.warning(f"_get_quote {ticker_symbol} attempt {attempt+1}: {e}")
            if attempt < retries:
                time.sleep(0.4)
    return {"price": None, "prev_close": None, "change_pct": None}


def _get_history(ticker_symbol: str, rng: str = "1mo") -> list:
    """抓 Yahoo Chart 日線收盤序列，回傳 [{date: 'MM/DD', value: float}, ...]"""
    import urllib.request as _urlr, urllib.parse as _urlp, datetime as _dt
    url = (f"https://query1.finance.yahoo.com/v8/finance/chart/"
           f"{_urlp.quote(ticker_symbol)}?interval=1d&range={rng}")
    try:
        req = _urlr.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with _urlr.urlopen(req, timeout=10) as r:
            d = json.loads(r.read())
        result = d["chart"]["result"][0]
        ts     = result["timestamp"]
        closes = result["indicators"]["quote"][0]["close"]
        out = []
        for t, c in zip(ts, closes):
            if c is None:
                continue
            out.append({"date": _dt.datetime.fromtimestamp(t).strftime("%m/%d"),
                        "value": round(float(c), 2)})
        return out
    except Exception as e:
        logger.warning(f"_get_history {ticker_symbol} {rng} failed: {e}")
        return []


def _get_history_raw(ticker_symbol: str, rng: str = "1mo") -> dict:
    """抓 Yahoo Chart 日線收盤，回傳 {YYYY-MM-DD: 未四捨五入收盤}。

    與 `_get_history` 的差別：
      ① 不做 round(2)——匯率交叉計算需保留精度（KRW/TWD 量級 0.0xxx，round(2) 會歸零）
      ② 以日期為 key，供兩檔序列（X 與 USD/TWD）對齊同一交易日後再相除／相乘
    """
    import urllib.request as _urlr, urllib.parse as _urlp, datetime as _dt
    url = (f"https://query1.finance.yahoo.com/v8/finance/chart/"
           f"{_urlp.quote(ticker_symbol)}?interval=1d&range={rng}")
    try:
        req = _urlr.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with _urlr.urlopen(req, timeout=12) as r:
            d = json.loads(r.read())
        result = d["chart"]["result"][0]
        ts     = result["timestamp"]
        closes = result["indicators"]["quote"][0]["close"]
        out = {}
        for t, c in zip(ts, closes):
            if c is None:
                continue
            out[_dt.datetime.fromtimestamp(t).strftime("%Y-%m-%d")] = float(c)
        return out
    except Exception as e:
        logger.warning(f"_get_history_raw {ticker_symbol} {rng} failed: {e}")
        return {}


def _build_sparkline(series: list, width: int = 100, height: int = 24, pad: float = 2.0) -> dict:
    """把 [(date, value), ...] 轉成 SVG polyline 座標 + 近一月變動。

    y 軸以「該序列自身 min~max」撐滿（非零基），因匯率波動幅度小（多在 ±3%），
    零基會把所有線壓成一條水平線、失去可讀性。
    """
    vals = [v for _, v in series]
    if len(vals) < 2:
        return {}
    lo, hi = min(vals), max(vals)
    span   = hi - lo
    n      = len(vals)
    x_max  = width - 2.0          # 右緣留 2 單位，避免末點圓點被裁掉半顆
    pts, area = [], []
    for i, v in enumerate(vals):
        x = i / (n - 1) * x_max
        # span 為 0（整月無波動）→ 畫在垂直置中線
        y = (height / 2) if span == 0 else height - pad - (v - lo) / span * (height - 2 * pad)
        pts.append(f"{x:.2f},{y:.2f}")
    first, last = vals[0], vals[-1]
    chg_1m = round((last - first) / first * 100, 2) if first else None
    return {
        "points":   " ".join(pts),
        "area":     f"0,{height} " + " ".join(pts) + f" {x_max},{height}",
        "chg_1m":   chg_1m,
        "last_x":   x_max,
        "last_y":   (height / 2) if span == 0 else height - pad - (last - lo) / span * (height - 2 * pad),
        "lo":       lo,
        "hi":       hi,
        "start_date": series[0][0],
        "end_date":   series[-1][0],
        "n":        n,
    }


# ── 日 K 線圖（v14）：美股技術面／匯率／原物料／加密貨幣共用 ───────────────────────────
# v13 前的走勢圖用 viewBox 0 0 100 24 ＋ preserveAspectRatio="none" 硬拉滿寬 → 圖被壓扁、無刻度。
# v14 改為「像素座標 viewBox（W×H）＋ 模板 width:100%／height:auto 等比縮放」：
#   右側 y 軸價格刻度、底部日期刻度、最新價虛線＋色塊標籤；文字與圓點都不會變形。
from itertools import count as _count
_KC_SEQ = _count(1)                      # clipPath id 流水號（同頁多張圖不可重複）
KC_MA = (("月線", 20, "#60a5fa"), ("季線", 60, "#a78bfa"), ("年線", 200, "#f59e0b"))


def _get_ohlc(ticker_symbol: str, rng: str = "2y") -> list:
    """Yahoo Chart 日線 OHLC，回傳 [{'d': 'YYYY-MM-DD', 'o','h','l','c'}, ...]（舊→新）。

    日期以交易所當地時區（meta.gmtoffset）換算，同交易所的兩檔（如 JPY=X 與 TWD=X）可直接按日對齊。
    range=2y：顯示 60 根 K 時，最左那根也要能往前取滿 200 日畫年線（60+200≈260 個交易日）。
    """
    import urllib.request as _urlr, urllib.parse as _urlp, datetime as _dt
    url = (f"https://query1.finance.yahoo.com/v8/finance/chart/"
           f"{_urlp.quote(ticker_symbol)}?interval=1d&range={rng}")
    for attempt in range(2):
        try:
            req = _urlr.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with _urlr.urlopen(req, timeout=12) as r:
                d = json.loads(r.read())
            res = d["chart"]["result"][0]
            off = res.get("meta", {}).get("gmtoffset", 0) or 0
            q   = res["indicators"]["quote"][0]
            ts  = res.get("timestamp") or []
            rows = {}
            for i, t in enumerate(ts):
                c = q["close"][i] if i < len(q["close"]) else None
                if c is None:
                    continue
                o = q["open"][i] if i < len(q["open"]) and q["open"][i] is not None else c
                h = q["high"][i] if i < len(q["high"]) and q["high"][i] is not None else c
                l = q["low"][i]  if i < len(q["low"])  and q["low"][i]  is not None else c
                day = _dt.datetime.fromtimestamp(t + off, _dt.timezone.utc).strftime("%Y-%m-%d")
                rows[day] = {"d": day, "o": float(o), "c": float(c),
                             "h": float(max(h, o, c)), "l": float(min(l, o, c))}
            return [rows[k] for k in sorted(rows)]      # 同日重複（盤中即時列）以最後一筆為準
        except Exception as e:
            logger.warning(f"_get_ohlc {ticker_symbol} attempt {attempt+1}: {e}")
            time.sleep(0.4)
    return []


def _axis_step(lo: float, hi: float, n: int = 5) -> float:
    """y 軸刻度間距：在 1/2/2.5/5×10^k 候選中，挑「落在 [lo, hi] 內的刻度條數」最接近 n 者
    （同樣接近時取較小間距＝較細）。不能只挑「≥ span/n 的最小間距」——那樣條數一定 ≤ n，實測常只剩 2–3 條。"""
    import math
    span = hi - lo
    if span <= 0:
        return 1.0
    base = 10 ** math.floor(math.log10(span / n))
    best = None
    for mag in (base / 10, base, base * 10):
        for m in (1, 2, 2.5, 5):
            step = m * mag
            cnt = math.floor(hi / step) - math.ceil(lo / step) + 1
            key = (abs(cnt - n), step)
            if best is None or key < best[0]:
                best = (key, step)
    return best[1]


def _step_decimals(step: float) -> int:
    s = f"{step:.8f}".rstrip("0").rstrip(".")
    return min(len(s.split(".")[1]), 5) if "." in s else 0


def _build_kchart(rows: list, dec: int = 2, n_show: int = 60,
                  W: int = 360, H: int = 190, ma=KC_MA, rsi: int = 0) -> dict:
    """日 K 幾何（像素座標 viewBox 0 0 W H，模板等比縮放，不會被拉扁）。

    rows：_get_ohlc() 格式（舊→新）。顯示最後 n_show 根；均線用全段歷史逐根往前取窗
    （滾動序列曲線，不是水平線）。y 值域貼齊 K 線高低＋月線／季線；年線可能離價格很遠，
    不納入值域以免把 K 線壓扁，超框段以 clipPath 裁掉、圖例標「框上方／下方」。
    rsi＞0：K 線下方加 RSI 副圖（與 K 線共用時間軸），日期刻度移到副圖下方，回傳的 H 為總高。
    """
    import math
    if len(rows) < 2:
        return {}
    closes = [r["c"] for r in rows]
    cdl    = rows[-n_show:]
    n, i0  = len(cdl), len(rows) - len(cdl)
    PL, PR, PT, PB = 4, 56, 8, 18            # 右側留 y 軸刻度、底部留日期
    px2, ph = W - PR, H - PT - PB
    slot    = (px2 - PL) / n
    bw      = max(slot * 0.64, 1.0)

    ma_series = []
    for lbl, win, col in ma:
        s = [sum(closes[i + 1 - win:i + 1]) / win if i + 1 >= win else None
             for i in range(i0, len(rows))]
        ma_series.append((lbl, win, col, s))

    lo = min(r["l"] for r in cdl)
    hi = max(r["h"] for r in cdl)
    near = [v for _, win, _, s in ma_series if win <= 60 for v in s if v is not None]
    d_lo, d_hi = min([lo] + near), max([hi] + near)
    pad = (d_hi - d_lo) * 0.06 if d_hi > d_lo else (abs(d_hi) * 0.01 or 1.0)
    d_lo, d_hi = d_lo - pad, d_hi + pad
    rng = d_hi - d_lo

    def _y(v):
        return round(PT + (d_hi - v) / rng * ph, 1)

    def _x(i):
        return round(PL + (i + 0.5) * slot, 1)

    candles = []
    for i, r in enumerate(cdl):
        up = r["c"] >= r["o"]
        top, bot = _y(max(r["o"], r["c"])), _y(min(r["o"], r["c"]))
        candles.append({
            "cx": _x(i), "x": round(_x(i) - bw / 2, 1), "w": round(bw, 1),
            "body_y": top, "body_h": max(round(bot - top, 1), 0.8),   # 最小實體高（十字線可見）
            "wick_hi": _y(r["h"]), "wick_lo": _y(r["l"]),
            "up": up, "color": "#ef4444" if up else "#22c55e",        # 台股慣例：紅漲綠跌
            "slot_x": round(PL + i * slot, 1), "slot_w": round(slot, 1),
            "d": r["d"][5:].replace("-", "/"),
            "o": _fmt(r["o"], dec), "h": _fmt(r["h"], dec),
            "l": _fmt(r["l"], dec), "c": _fmt(r["c"], dec),
        })

    step = _axis_step(d_lo, d_hi, 6 if H >= 240 else 5)   # 刻度約 5–6 條（大圖 6、小圖 5）
    sdec = _step_decimals(step)
    grid = [{"y": _y(k * step), "label": f"{k * step:,.{sdec}f}"}
            for k in range(math.ceil(d_lo / step), math.floor(d_hi / step) + 1)]

    idxs  = sorted({round(k * (n - 1) / 4) for k in range(5)})
    ticks = []
    for j, i in enumerate(idxs):
        if j == 0:
            ticks.append({"x": PL, "label": candles[i]["d"], "anchor": "start"})
        elif j == len(idxs) - 1:
            ticks.append({"x": px2, "label": candles[i]["d"], "anchor": "end"})
        else:
            ticks.append({"x": candles[i]["cx"], "label": candles[i]["d"], "anchor": "middle"})

    last = cdl[-1]["c"]
    ma_lines, ma_marks, ma_out, ma_vals = [], [], [], {}
    for lbl, win, col, s in ma_series:
        mv = s[-1]
        if mv is None:
            continue
        ma_vals[lbl] = mv
        item = {"label": lbl, "val": _fmt(mv, dec), "color": col,
                "pct": round((last - mv) / mv * 100, 1) if mv else 0.0,
                "side": "上方" if mv > last else "下方"}
        if any(d_lo <= v <= d_hi for v in s if v is not None):
            pts = [f"{_x(i)},{_y(v)}" for i, v in enumerate(s) if v is not None]
            ma_lines.append({"label": lbl, "color": col, "points": " ".join(pts)})
            ma_marks.append(item)
        else:
            ma_out.append(item)                    # 全段在框外：不畫線、圖例列文字

    last_y = _y(last)
    first  = cdl[0]["c"]

    # v20：RSI 副圖（Jeff：「RSI 放在股票下面超混亂」→ 併進 K 線圖，與 K 線同一條時間軸）
    H_total, rsi_d, hit_h = H, None, ph
    if rsi:
        def _rsi_at(i):
            # 與 fetch_spx_technical._rsi 同算法（近 N 日漲跌幅簡單平均），副圖末點才會跟文字裡的 RSI 對得上
            if i < rsi:
                return None
            dd = [closes[j] - closes[j - 1] for j in range(i - rsi + 1, i + 1)]
            g = sum(x for x in dd if x > 0) / rsi
            l = sum(-x for x in dd if x < 0) / rsi
            return 100.0 if l == 0 else 100 - 100 / (1 + g / l)
        rvals = [_rsi_at(i) for i in range(i0, len(rows))]
        r_top, r_h = PT + ph + 14, 56
        r_bot = r_top + r_h
        H_total, hit_h = r_bot + PB, r_bot - PT

        def _yr(v):
            return round(r_top + (100 - v) / 100 * r_h, 1)

        for c, v in zip(candles, rvals):
            c["rsi"] = "" if v is None else f"{v:.1f}"
        lv = next((v for v in reversed(rvals) if v is not None), None)
        if lv is not None:
            rsi_d = {
                "period": rsi, "top": r_top, "bot": r_bot, "h": r_h,
                "y70": _yr(70), "y50": _yr(50), "y30": _yr(30),
                "points": " ".join(f"{_x(i)},{_yr(v)}" for i, v in enumerate(rvals) if v is not None),
                "last": round(lv, 1), "last_y": _yr(lv),
                "last_lab_y": min(max(_yr(lv), r_top + 7.5), r_bot - 7.5),
                "last_color": "#ef4444" if lv >= 70 else ("#22c55e" if lv <= 30 else "#64748b"),
            }

    return {
        "uid": f"kc{next(_KC_SEQ)}", "W": W, "H": H_total,
        "rsi": rsi_d, "hit_h": hit_h,
        "pl": PL, "px2": px2, "pt": PT, "ph": ph,
        "grid": grid, "ticks": ticks, "candles": candles,
        "ma_lines": ma_lines, "ma_marks": ma_marks, "ma_out": ma_out, "ma_vals": ma_vals,
        "last": last, "last_fmt": _fmt(last, dec), "last_y": last_y,
        "last_lab_y": min(max(last_y, PT + 7.5), PT + ph - 7.5),
        "last_color": candles[-1]["color"],
        "chg": round((last - first) / first * 100, 2) if first else 0.0,
        "lo": _fmt(lo, dec), "hi": _fmt(hi, dec),
        "pos": (last - lo) / (hi - lo) if hi > lo else 0.5,
        "n": n, "start": cdl[0]["d"], "end": cdl[-1]["d"],
    }


def _kc_trend_note(kc: dict) -> str:
    """由日 K 幾何產生一句趨勢解說：近 3 個月漲跌＋均線位置＋區間位置"""
    if not kc:
        return ""
    last, mv = kc["last"], kc.get("ma_vals", {})
    parts = [f"近 3 個月 {kc['chg']:+.2f}%"]
    order = [l for l in ("月線", "季線", "年線") if l in mv]
    above = [l for l in order if last >= mv[l]]
    below = [l for l in order if last < mv[l]]
    if order:
        if not below:
            bull = len(order) == 3 and mv["月線"] > mv["季線"] > mv["年線"]
            parts.append("站上" + "、".join(above) + ("，均線多頭排列" if bull else ""))
        elif not above:
            bear = len(order) == 3 and mv["月線"] < mv["季線"] < mv["年線"]
            parts.append("跌破" + "、".join(below) + ("，均線空頭排列" if bear else ""))
        else:
            parts.append("站上" + "、".join(above) + "，但跌破" + "、".join(below))
    pos = kc.get("pos", 0.5)
    parts.append("處於 3 個月區間高檔" if pos >= 0.8 else
                 ("處於 3 個月區間低檔" if pos <= 0.2 else "處於 3 個月區間中段"))
    return "，".join(parts)


def _fmt(price, decimals=2):
    if price is None:
        return "N/A"
    if price >= 10000:
        return f"{price:,.0f}"
    return f"{price:,.{decimals}f}"


def _get_fred_csv(series_id: str, n_rows: int = 10, retries: int = 1) -> list:
    """從 FRED 抓 CSV，回傳最後 n 筆 [(date_str, value_float), ...]；含 retry。
    只抓近兩年（cosd）以縮小 payload：整條序列（如 DFEDTARU 回溯 1982、DGS10 回溯 1962）
    動輒上千列，在 FRED 間歇卡讀取時大幅拉高逾時機率；近兩年足以取得最後 n 筆。
    FRED 從本機行為呈雙峰（<1s 回應，或整段卡死）→ read timeout 壓到 6s、retries=1，
    卡住時 ~12s 內快速 fail 到央行利率的官網 secondary；逾時本身已具間隔，
    只在 HTTP 非 200（如限流）時短暫 backoff，逾時不再額外 sleep（避免拖慢整體）。"""
    cosd = (date.today() - timedelta(days=730)).strftime("%Y-%m-%d")
    url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}&cosd={cosd}"
    last_err = None
    for attempt in range(retries + 1):
        try:
            # ⚠️ 不可帶 "Mozilla/5.0" User-Agent：FRED 會把它當可疑爬蟲、讀取直接卡死到逾時
            #    （2026/09/16 實測：帶 Mozilla 25 秒逾時、預設 python-requests UA 0.4 秒回 200）。
            #    上方註解所稱「雙峰行為」即此原因，並非 FRED 本身不穩。
            resp = requests.get(url, timeout=(5, 6))
            if resp.status_code != 200:
                last_err = f"HTTP {resp.status_code}"
                if attempt < retries:
                    time.sleep(0.8)
                continue
            lines = resp.text.strip().split("\n")[1:]
            results = []
            for line in lines[-n_rows:]:
                parts = line.split(",")
                if len(parts) == 2 and parts[1] != ".":
                    results.append((parts[0], float(parts[1])))
            if results:
                return results
        except Exception as e:
            last_err = str(e)
    logger.warning(f"FRED {series_id} failed after {retries+1} tries: {last_err}")
    return []


def _read_last_cb_rate(name: str):
    """從上次 cache_data.json 讀取已成功抓到的央行利率（fallback 用）。
    回傳 (rate_str, source_str) 或 (None, None)。"""
    try:
        if not os.path.exists(CACHE_FILE):
            return (None, None)
        with open(CACHE_FILE, "r") as f:
            cache = json.load(f)
        rate = cache.get("data", {}).get("cb_rates", {}).get(name, {}).get("rate")
        ts = cache.get("timestamp", "")
        return (rate, ts[:10] if ts else None)
    except Exception as e:
        logger.warning(f"Read last {name} rate from cache failed: {e}")
        return (None, None)


def _scrape_fed_official() -> str:
    """爬 federalreserve.gov 抓最新 FOMC 目標區間（FRED fallback）"""
    try:
        import re as _re
        resp = requests.get(
            "https://www.federalreserve.gov/monetarypolicy/openmarket.htm",
            headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        # 找所有 "X.XX-X.XX" 格式的目標區間，page 由近至遠排序，第一個即最新
        m = _re.search(r'<td[^>]*>(\d+\.\d+)-(\d+\.\d+)</td>', resp.text)
        if m:
            return f"{float(m.group(1)):.2f}–{float(m.group(2)):.2f}"
    except Exception as e:
        logger.warning(f"Fed official scrape failed: {e}")
    return ""


def _scrape_ecb_official() -> str:
    """爬 ecb.europa.eu 抓最新 Deposit facility rate（FRED fallback）"""
    try:
        import re as _re
        resp = requests.get(
            "https://www.ecb.europa.eu/stats/policy_and_exchange_rates/key_ecb_interest_rates/html/index.en.html",
            headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        # 抓 Deposit facility 表格的第一個 <tr>
        m = _re.search(r'Deposit facility.*?</thead>(.*?)</table>', resp.text, _re.DOTALL)
        if m:
            first_row = _re.search(r'<tr[^>]*>(.*?)</tr>', m.group(1), _re.DOTALL)
            if first_row:
                cells = _re.findall(r'<t[dh][^>]*>(.*?)</t[dh]>', first_row.group(1), _re.DOTALL)
                cells = [_re.sub(r'<[^>]+>', ' ', c).strip() for c in cells]
                # 表格欄位：年、日期、Deposit、Main refi (low)、-、Main refi (high)
                for c in cells:
                    if _re.match(r'^\d+\.\d+$', c):
                        return f"{float(c):.2f}"
    except Exception as e:
        logger.warning(f"ECB official scrape failed: {e}")
    return ""


def _scrape_boj_official() -> str:
    """爬 BOJ 政策利率（FRED fallback）— 從 trading economics meta description 抓最新值"""
    try:
        import re as _re
        resp = requests.get(
            "https://tradingeconomics.com/japan/interest-rate",
            headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        # 主：<meta name="description"> 內 "interest rate in Japan was last recorded at X.XX percent"
        m = _re.search(
            r'<meta[^>]*name="description"[^>]*content="[^"]*?(\d+\.\d+)\s*percent',
            resp.text, _re.IGNORECASE)
        if m:
            return f"{float(m.group(1)):.2f}"
    except Exception as e:
        logger.warning(f"BOJ official scrape failed: {e}")
    return ""


def _scrape_boe_official() -> str:
    """爬 BoE 官網首頁 Bank Rate（主要政策利率）"""
    try:
        import re as _re
        resp = requests.get(
            "https://www.bankofengland.co.uk/",
            headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        # 首頁顯示 "Bank Rate X.XX%"（不同 HTML 結構，用較寬鬆的 pattern）
        m = _re.search(r'Bank Rate[^0-9%]{1,80}(\d+\.\d+)\s*%', resp.text, _re.DOTALL)
        if m:
            return f"{float(m.group(1)):.2f}"
    except Exception as e:
        logger.warning(f"BoE official scrape failed: {e}")
    return ""


def _scrape_boe_tradingeconomics() -> str:
    """BoE 備援：tradingeconomics meta description"""
    try:
        import re as _re
        resp = requests.get(
            "https://tradingeconomics.com/united-kingdom/interest-rate",
            headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        m = _re.search(
            r'<meta[^>]*name="description"[^>]*content="[^"]*?(\d+\.\d+)\s*percent',
            resp.text, _re.IGNORECASE)
        if m:
            return f"{float(m.group(1)):.2f}"
    except Exception as e:
        logger.warning(f"BoE TE scrape failed: {e}")
    return ""


def _scrape_pboc_omo() -> str:
    """爬 PBOC 7 天逆回購利率（央行政策利率，對標 Fed Funds / ECB DFR / BoE Bank Rate）
    來源：tradingeconomics（中國央行政策利率）"""
    try:
        import re as _re
        resp = requests.get(
            "https://tradingeconomics.com/china/interest-rate",
            headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        m = _re.search(
            r'<meta[^>]*name="description"[^>]*content="[^"]*?(\d+\.\d+)\s*percent',
            resp.text, _re.IGNORECASE)
        if m:
            return f"{float(m.group(1)):.2f}"
    except Exception as e:
        logger.warning(f"PBOC OMO scrape failed: {e}")
    return ""


def _lpr_date(y: int, m: int) -> date:
    """PBOC LPR 每月 20 日 09:00 公布，遇週末順延至週一（中國國定假日未處理）"""
    d = date(y, m, 20)
    return d + timedelta(days={5: 2, 6: 1}.get(d.weekday(), 0))


def _next_pboc_lpr_date() -> str:
    """下次 LPR 公布日（台北日期；當月已過則取下月）"""
    today = datetime.now(TAIPEI_TZ).date()
    d = _lpr_date(today.year, today.month)
    if d < today:
        y, m = (today.year + 1, 1) if today.month == 12 else (today.year, today.month + 1)
        d = _lpr_date(y, m)
    return d.strftime("%Y/%m/%d")


# ============================================================
# 備援抓取：TradingView → FRED（ForexFactory 未回填實際值時）
# ============================================================

def _fetch_tv_actuals(date_from: str, date_to: str) -> dict:
    """
    TradingView 經濟日曆 API（主備援）
    回傳：{ normalized_title: actual_str }
    端點：https://economic-calendar.tradingview.com/events
    """
    try:
        resp = requests.get(
            "https://economic-calendar.tradingview.com/events",
            headers={"User-Agent": "Mozilla/5.0", "Origin": "https://www.tradingview.com"},
            params={"from": date_from, "to": date_to,
                    "countries": "US,CN,EU,JP,TW"},
            timeout=10,
        )
        if resp.status_code != 200:
            return {}
        events = resp.json()
        if not isinstance(events, list):
            events = events.get("result", events.get("events", []))
        result = {}
        for e in events:
            actual = e.get("actual")
            if actual is not None:
                title_key = e.get("title", "").lower().strip()
                result[title_key] = str(actual)
        return result
    except Exception as ex:
        logger.warning(f"TradingView actuals failed: {ex}")
        return {}


def _match_tv_actual(ff_title: str, tv_actuals: dict) -> str:
    """
    把 ForexFactory 的事件標題對應到 TradingView 的實際值
    ⚠️ 關鍵：MoM / YoY / QoQ 期間必須嚴格匹配，不可跨期間互相汙染
    （例：FF "PPI m/m" 不可匹配 TV "PPI YoY"）
    """
    import re

    def _normalize(t: str):
        """回傳 (base, period) 兩部分。period ∈ {mom, yoy, qoq, none}"""
        s = t.lower().strip()
        # 拿掉修訂詞（不影響期間辨識）
        s = re.sub(r'\s*(final|preliminary|prelim|flash|revised|advance)\s*$', '', s).strip()
        # 偵測期間後綴並拿掉
        m = re.search(r'\s*(m/m|mom|q/q|qoq|y/y|yoy)\s*$', s)
        if m:
            tag = m.group(1).replace('/', '')
            period = {'mm': 'mom', 'qq': 'qoq', 'yy': 'yoy'}.get(tag, tag)
            base = s[:m.start()].strip()
        else:
            period, base = 'none', s
        return base, period

    ff_base, ff_period = _normalize(ff_title)

    # 1. 直接比對（期間必須相同）
    for tv_title, val in tv_actuals.items():
        tv_base, tv_period = _normalize(tv_title)
        if ff_base == tv_base and ff_period == tv_period:
            return val

    # 2. 關鍵詞包含比對（同期間、取最長匹配）
    best_match, best_len = "", 0
    for tv_title, val in tv_actuals.items():
        tv_base, tv_period = _normalize(tv_title)
        if ff_period != tv_period:   # 期間不同絕對不匹配
            continue
        if ff_base and (ff_base in tv_base or tv_base in ff_base):
            if len(tv_base) > best_len:
                best_match, best_len = val, len(tv_base)
    return best_match


# FRED 備援（TradingView 找不到時的第二道防線）
FRED_BACKUP_MAP = [
    # title 關鍵字（lower）          FRED series ID          格式
    ("core pce",                   "PCEPILFE",             "mom_pct"),
    ("pce price index",            "PCEPI",                "mom_pct"),
    ("core cpi",                   "CPILFESL",             "mom_pct"),
    ("cpi m/m",                    "CPIAUCSL",             "mom_pct"),
    ("cpi y/y",                    "CPIAUCSL",             "yoy_pct"),
    ("final gdp",                  "A191RL1Q225SBEA",      "level_1dp_pct"),
    ("gdp q/q",                    "A191RL1Q225SBEA",      "level_1dp_pct"),
    ("nonfarm payrolls",           "PAYEMS",               "mom_abs_k"),
    ("non-farm payrolls",          "PAYEMS",               "mom_abs_k"),
    ("unemployment rate",          "UNRATE",               "level_1dp_pct"),
]


def _fetch_actual_from_fred(title: str) -> str:
    """FRED 備援（第二層）：針對標準宏觀指標"""
    title_l = title.lower()
    for keyword, series_id, fmt in FRED_BACKUP_MAP:
        if keyword in title_l:
            try:
                n = 14 if fmt == "yoy_pct" else 3
                rows = _get_fred_csv(series_id, n_rows=n)
                if not rows:
                    return ""
                v = rows[-1][1]
                if fmt == "level_1dp":
                    return f"{v:.1f}"
                elif fmt == "level_1dp_pct":
                    return f"{v:.1f}%"
                elif fmt == "mom_pct":
                    if len(rows) >= 2:
                        pct = (v - rows[-2][1]) / rows[-2][1] * 100 if rows[-2][1] else 0
                        return f"{pct:+.1f}%"
                elif fmt == "yoy_pct":
                    if len(rows) >= 13:
                        pct = (v - rows[-13][1]) / rows[-13][1] * 100 if rows[-13][1] else 0
                        return f"{pct:+.1f}%"
                elif fmt == "mom_abs_k":
                    if len(rows) >= 2:
                        return f"{(v - rows[-2][1]) * 1000:+,.0f}K"
            except Exception as e:
                logger.warning(f"FRED backup {series_id} failed: {e}")
            break
    return ""


def _next_meeting(schedule: list) -> str:
    today = date.today()
    for d in schedule:
        if d >= today:
            return d.strftime("%Y/%m/%d")
    return schedule[-1].strftime("%Y/%m/%d") if schedule else "N/A"


# ============================================================
# 解釋文字生成
# ============================================================

# 各幣對的中文名稱與漲/跌時的解讀（從 TWD 視角）
_FX_META = {
        "美元 (USD/TWD)":      ("美元",     "美元對台幣升值（外資匯出壓力增、進口成本上升）", "美元對台幣貶值（外資匯入支撐、進口成本下降）"),
        "人民幣 (CNY/TWD)":    ("人民幣",   "人民幣對台幣升值（中國經濟信心回升或政策引導）", "人民幣對台幣貶值（中國資本外流壓力或政策寬鬆）"),
        "歐元 (EUR/TWD)":      ("歐元",     "歐元對台幣升值（歐洲經濟優於預期或 ECB 鷹派）",   "歐元對台幣貶值（歐洲經濟疲弱或美元避險需求）"),
        "英鎊 (GBP/TWD)":      ("英鎊",     "英鎊對台幣升值（英國經濟韌性或 BoE 偏鷹）",       "英鎊對台幣貶值（英國經濟下行壓力）"),
        "瑞士法郎 (CHF/TWD)":  ("瑞郎",     "瑞郎對台幣升值（避險資金流入、SNB 偏鷹）",        "瑞郎對台幣貶值（全球風險偏好回升、避險消退）"),
        "日圓 (JPY/TWD)":      ("日圓",     "日圓對台幣升值（避險資金湧入或日銀調整政策）",     "日圓對台幣貶值（日本出口導向但進口通膨壓力）"),
        "韓元 (KRW/TWD)":      ("韓元",     "韓元對台幣升值（外資回流韓股）",                   "韓元對台幣貶值（外資流出壓力）"),
    "澳幣 (AUD/TWD)":      ("澳幣",     "澳幣對台幣升值（大宗商品需求回升或中國經濟改善）", "澳幣對台幣貶值（商品價格走弱或全球風險趨避）"),
}


def _fx_day_sentence(item: dict, in_cell: bool = False) -> str:
    """單檔匯率「當日」解讀。in_cell=True（放在該檔日 K 下方）時：小波動也寫一句、主詞改「今日」"""
    name, c = item["name"], item.get("change_pct")
    if c is None:
        return ""
    if "DXY" in name:
        if   c >  0.5: return f"DXY 美元指數上漲 {c:+.2f}%，美元全面走強，非美貨幣承壓"
        elif c >  0.1: return f"DXY 小幅走強 {c:+.2f}%，美元偏強格局"
        elif c < -0.5: return f"DXY 下跌 {c:+.2f}%，美元走弱，非美貨幣反彈"
        elif c < -0.1: return f"DXY 微跌 {c:+.2f}%，美元稍弱"
        return "DXY 持平，匯市觀望"
    meta = _FX_META.get(name)
    if not meta:
        return ""
    cname, up_reason, dn_reason = meta
    if abs(c) < 0.2:
        return f"今日 {c:+.2f}%，{cname}對台幣窄幅波動" if in_cell else ""
    head = "今日" if in_cell else name
    return f"{head} {'↑' if c > 0 else '↓'} {abs(c):.2f}%：{up_reason if c > 0 else dn_reason}"


def _fx_commentary(fx_list: list) -> str:
    """從 TWD 視角解釋匯率變動：X/TWD ↑ = X 對 TWD 升值（TWD 貶值）；DXY ↑ = 美元走強。"""
    parts = [s for s in (_fx_day_sentence(i) for i in fx_list) if s]
    return "<br>".join(p + "。" for p in parts) if parts else "匯率整體變動不大，市場觀望氣氛濃厚。"


def _fx_notes(fx_list: list) -> dict:
    """每檔匯率一段解說（v14：放在各自日 K 下方）＝當日解讀＋近 3 個月趨勢，回傳 {name: str}"""
    out = {}
    for item in fx_list:
        parts = [p for p in (_fx_day_sentence(item, in_cell=True), _kc_trend_note(item.get("kc"))) if p]
        out[item["name"]] = "；".join(parts) + "。" if parts else ""
    return out


def _yield_commentary(yields: dict) -> str:
    """根據殖利率數據生成解釋"""
    y2  = yields.get("2Y",  {}).get("yield")
    y10 = yields.get("10Y", {}).get("yield")
    spread = yields.get("spread_10y_2y")

    parts = []

    # 利差解讀
    if spread is not None:
        if spread < 0:
            parts.append(f"殖利率曲線倒掛（10Y-2Y 利差 {spread:+.0f}bps），市場隱含衰退預期")
        elif spread < 20:
            parts.append(f"殖利率曲線接近平坦（利差 {spread:.0f}bps），經濟前景不確定性高")
        elif spread < 80:
            parts.append(f"殖利率曲線正常化（利差 {spread:.0f}bps），市場預期經濟溫和成長")
        else:
            parts.append(f"殖利率曲線陡峭化（利差 {spread:.0f}bps），市場定價未來通膨或降息預期")

    # 10Y 絕對水位
    if y10 is not None:
        if y10 > 5.0:
            parts.append(f"10Y 殖利率高於 5%（{y10:.2f}%），長天期融資成本壓力大，股市估值承壓")
        elif y10 > 4.5:
            parts.append(f"10Y 殖利率處於 {y10:.2f}% 高位，成長股估值面臨壓力")
        elif y10 < 3.5:
            parts.append(f"10Y 殖利率降至 {y10:.2f}%，反映市場避險或降息預期")

    # 短端變動
    chg_2y = yields.get("2Y", {}).get("change_bps")
    if chg_2y is not None and abs(chg_2y) >= 5:
        direction = "上升" if chg_2y > 0 else "下降"
        parts.append(f"2Y 利率單日{direction} {abs(chg_2y):.0f}bps，反映市場對 Fed 政策預期調整")

    return "<br>".join(p + "。" for p in parts) if parts else "殖利率變動不大，市場等待新催化劑。"


def _sentiment_commentary(vix_price: float = None, vix_chg: float = None,
                           pc_data: dict = None) -> str:
    """根據 VIX + Put/Call Ratio 生成市場情緒解釋"""
    parts = []

    # ── VIX 解讀 ──
    if vix_price is not None:
        if vix_price > 40:
            parts.append(f"VIX 飆至 {vix_price:.1f}，已進入歷史前 5% 高位區間，"
                         f"隱含 S&P 500 未來 30 日年化波動率約 {vix_price:.0f}%，"
                         f"選擇權市場定價劇烈震盪")
        elif vix_price > 30:
            parts.append(f"VIX {vix_price:.1f}，高於長期均值（19-20）超過 50%，"
                         f"避險需求顯著升溫，市場預期未來一個月波動加劇")
        elif vix_price > 25:
            parts.append(f"VIX {vix_price:.1f}，高於長期均值，"
                         f"市場不確定性上升，避險成本增加")
        elif vix_price > 20:
            parts.append(f"VIX {vix_price:.1f}，略高於長期均值，市場存在一定不安情緒")
        elif vix_price > 15:
            parts.append(f"VIX {vix_price:.1f}，處於正常區間（長期均值 19-20），市場波動溫和")
        else:
            parts.append(f"VIX 僅 {vix_price:.1f}，處於歷史低位，市場極度自滿，"
                         f"低波動環境下需警惕突發事件衝擊")

        if vix_chg is not None and abs(vix_chg) >= 5:
            if vix_chg > 15:
                parts.append(f"VIX 單日暴漲 {vix_chg:+.1f}%，選擇權避險需求急遽升溫")
            elif vix_chg > 5:
                parts.append(f"VIX 單日上升 {vix_chg:+.1f}%，避險情緒明顯加重")
            elif vix_chg < -10:
                parts.append(f"VIX 單日大跌 {vix_chg:+.1f}%，恐慌快速消退")
            elif vix_chg < -5:
                parts.append(f"VIX 單日回落 {vix_chg:+.1f}%，市場緊張情緒緩解")

    # ── Put/Call Ratio 解讀 ──
    if pc_data and pc_data.get("current") is not None:
        pc = pc_data["current"]
        puts_per_100c = int(round(pc * 100))
        if pc >= 1.20:
            parts.append(f"Put/Call Ratio {pc:.2f}（每 100 口 call 對應 {puts_per_100c} 口 put），"
                         f"put 量遠高於 call，市場極度避險；歷史上此區間後常見技術性反彈")
        elif pc >= 1.00:
            parts.append(f"Put/Call Ratio {pc:.2f}（每 100 口 call 對應 {puts_per_100c} 口 put），"
                         f"put 主導，看空情緒偏濃")
        elif pc >= 0.80:
            parts.append(f"Put/Call Ratio {pc:.2f}（每 100 口 call 對應 {puts_per_100c} 口 put），"
                         f"略偏空但接近中性")
        elif pc >= 0.65:
            parts.append(f"Put/Call Ratio {pc:.2f}（每 100 口 call 對應 {puts_per_100c} 口 put），"
                         f"略偏多")
        elif pc >= 0.50:
            parts.append(f"Put/Call Ratio {pc:.2f}（每 100 口 call 對應 {puts_per_100c} 口 put），"
                         f"call 主導，看多情緒明確")
        else:
            parts.append(f"Put/Call Ratio {pc:.2f}（每 100 口 call 對應 {puts_per_100c} 口 put），"
                         f"call 量遠高於 put，市場極度貪婪；歷史上此區間後常見短線拉回")

        chg = pc_data.get("change")
        if chg is not None and abs(chg) >= 0.10:
            direction = "急升" if chg > 0 else "驟降"
            parts.append(f"P/C 比率較前日{direction} {chg:+.2f}，情緒轉折劇烈")

    return "<br>".join(p + "。" for p in parts) if parts else "市場情緒數據暫無法取得。"


def _tech_notes(tech: dict) -> dict:
    """SPX/SOX/TAIEX 各一段技術面解說（v14：放在各自日 K 下方），回傳 {key: str}"""
    out = {}
    for key in ('spx', 'sox', 'twii'):
        t = tech.get(key, {})
        if not t.get('ok'):
            continue
        name = t['name']
        price, m20, m60, m200 = t['price'], t['ma20'], t['ma60'], t['ma200']
        rsi, pct_high = t['rsi'], t['pct_high']

        # 趨勢
        if price > m20 > m60 > m200:
            trend = f"<b>{name}</b> 多頭排列穩固（現價站上月＞季＞年線），趨勢健康"
        elif price > m60 and price > m200 and price > m20:
            trend = f"<b>{name}</b> 多頭趨勢（站上月、季、年線）"
        elif price > m60 and price > m200:
            trend = f"<b>{name}</b> 多頭趨勢（站上季線與年線，月線拉回中）"
        elif price < m60 and price < m200:
            trend = f"<b>{name}</b> 空頭趨勢（跌破季線與年線），動能轉弱"
        else:
            trend = f"<b>{name}</b> 進入盤整（均線糾結）"

        # 距 52W 高
        if pct_high >= -3:
            high_lbl = f"距 52W 高 {pct_high:+.1f}%（強勢區，逼近高點）"
        elif pct_high >= -10:
            high_lbl = f"距 52W 高 {pct_high:+.1f}%（強勢區）"
        elif pct_high >= -20:
            high_lbl = f"距 52W 高 {pct_high:+.1f}%（回檔區）"
        else:
            high_lbl = f"距 52W 高 {pct_high:+.1f}%（深度回檔）"

        # RSI
        if rsi >= 70:
            rsi_lbl = f"RSI {rsi} <b>超買</b>（短線需留意回檔）"
        elif rsi >= 60:
            rsi_lbl = f"RSI {rsi}（偏多動能強）"
        elif rsi >= 50:
            rsi_lbl = f"RSI {rsi}（中性偏多）"
        elif rsi >= 40:
            rsi_lbl = f"RSI {rsi}（中性偏弱）"
        elif rsi >= 30:
            rsi_lbl = f"RSI {rsi}（偏弱）"
        else:
            rsi_lbl = f"RSI {rsi} <b>超賣</b>（技術面可能反彈）"

        out[key] = f"{trend}；{high_lbl}；{rsi_lbl}。"

    return out


def _tech_commentary(tech: dict) -> str:
    """根據美股技術面數據生成 SPX/SOX 文字總結（相容舊介面；v14 儀表板改逐檔顯示 _tech_notes）"""
    notes = _tech_notes(tech)
    return "<br>".join(notes[k] for k in ('spx', 'sox') if k in notes)


def _commodity_notes(cm) -> dict:
    """原物料＋加密每檔的解說句（v14：放在各自日 K 下方），回傳 {name: [句子, ...]}。

    每檔至少一句：當日變動解讀（無特別訊號時寫「變動不大」）＋ 近 3 個月趨勢（由日 K 推導）。
    """
    cm_list = list(cm.values()) if isinstance(cm, dict) else list(cm)

    # 建 dict 供多品項比較邏輯使用
    cm_dict = {c["name"]: c for c in cm_list}
    notes = {}

    for item in cm_list:
        name = item["name"]
        c = item.get("change_pct")
        p = item.get("price", 0) or 0
        parts = []

        # ── WTI 原油 ──
        if name == "WTI 原油":
            if c is not None:
                if   c >  3: parts.append(f"WTI 原油大漲 {c:+.2f}% 至 ${p:.2f}，可能受地緣衝突升級（中東局勢/制裁）或 OPEC+ 減產等供給面因素推動")
                elif c >  1: parts.append(f"WTI 上漲 {c:+.2f}% 至 ${p:.2f}，供需面偏緊")
                elif c < -3: parts.append(f"WTI 重挫 {c:+.2f}% 至 ${p:.2f}，可能反映全球需求放緩預期、美國庫存意外增加或 OPEC+ 增產訊號")
                elif c < -1: parts.append(f"WTI 下跌 {c:+.2f}% 至 ${p:.2f}，需求面偏弱")
                else:        parts.append(f"WTI 原油 ${p:.2f}（{c:+.2f}%），價格窄幅震盪")
            if   p > 90: parts.append(f"油價處於 ${p:.0f} 高位，推升運輸與製造成本，通膨壓力不利 Fed 轉向寬鬆")
            elif 0 < p < 60: parts.append(f"油價跌至 ${p:.0f} 低位，有利消費者但打擊能源類股獲利")

        # ── 布蘭特原油（當日變動＋ Brent-WTI 價差）──
        elif name == "布蘭特原油":
            if c is not None and abs(c) > 1:
                parts.append(f"布蘭特{'上漲' if c > 0 else '下跌'} {c:+.2f}% 至 ${p:.2f}")
            wti_p = cm_dict.get("WTI 原油", {}).get("price", 0) or 0
            if p and wti_p:
                spread = p - wti_p
                if spread > 8:
                    parts.append(f"Brent-WTI 價差擴至 ${spread:.1f}，反映國際市場供給緊於美國")
                else:
                    parts.append(f"Brent-WTI 價差 ${spread:.1f}，處常態區間")

        # ── 天然氣 ──
        elif name == "天然氣":
            if c is not None and abs(c) > 1.5:
                direction = "上漲" if c > 0 else "下跌"
                reason = "冬季取暖需求或供給中斷" if c > 0 else "暖冬或庫存充足"
                parts.append(f"天然氣{direction} {abs(c):.2f}% 至 ${p:.3f}，{reason}，影響電力與工業成本")

        # ── 黃金 ──
        elif name == "黃金":
            if c is not None:
                if   c >  1.5: parts.append(f"黃金大漲 {c:+.2f}% 至 ${p:,.0f}，避險需求與央行購金雙重推動，實質利率下行預期支撐金價")
                elif c >  0.3: parts.append(f"黃金上漲 {c:+.2f}% 至 ${p:,.0f}，避險買盤持續")
                elif c < -1.5: parts.append(f"黃金下跌 {c:+.2f}%，美元走強或實質利率上升壓抑金價")
                elif c < -0.3: parts.append(f"黃金微跌 {c:+.2f}%，獲利了結賣壓")
            if p > 4000:
                parts.append(f"金價 ${p:,.0f} 處於歷史高位，反映去美元化趨勢與全球央行儲備多元化")

        # ── 白銀 ──
        elif name == "白銀":
            if c is not None and abs(c) > 1.5:
                direction = "上漲" if c > 0 else "下跌"
                parts.append(f"白銀{direction} {abs(c):.2f}%，兼具工業（光伏、電子）與貴金屬屬性，{'跟隨金價走強' if c > 0 else '工業需求疑慮拖累'}")

        # ── 銅 ──
        elif name == "銅":
            if c is not None:
                if abs(c) > 1.5:
                    direction = "上漲" if c > 0 else "下跌"
                    signal = "全球製造業 PMI 改善或中國基建需求回升" if c > 0 else "工業需求放緩，中國經濟復甦不如預期"
                    parts.append(f"銅價{direction} {abs(c):.2f}% 至 ${p:.3f}/磅，「銅博士」暗示{signal}")
                elif abs(c) > 0.5:
                    direction = "小漲" if c > 0 else "小跌"
                    parts.append(f"銅價{direction} {abs(c):.2f}%，反映工業活動溫和波動")

        # ── BTC ──
        elif name == "BTC":
            if c is not None:
                if   c >  5: parts.append(f"BTC 大漲 {c:+.2f}% 至 ${p:,.0f}，機構資金流入或監管利多，風險偏好顯著回升")
                elif c >  2: parts.append(f"BTC 上漲 {c:+.2f}%，加密市場情緒偏多")
                elif c < -5: parts.append(f"BTC 重挫 {c:+.2f}%，流動性收緊或大戶拋售，風險資產全面承壓")
                elif c < -2: parts.append(f"BTC 下跌 {c:+.2f}%，加密市場風險偏好下降")
                else:        parts.append(f"BTC ${p:,.0f}（{c:+.2f}%），窄幅整理")

        # ── ETH（與 BTC 相對表現）──
        elif name == "ETH":
            btc_c = cm_dict.get("BTC", {}).get("change_pct")
            if c is not None and btc_c is not None:
                if   c - btc_c >  3: parts.append("ETH 明顯跑贏 BTC，山寨幣輪動行情啟動")
                elif btc_c - c >  3: parts.append("BTC 獨強、ETH 落後，資金集中流向比特幣避險")

        if not parts and c is not None:              # 無專屬規則時依幅度給一句（不可一律寫「變動不大」）
            if abs(c) < 1:
                parts.append(f"今日 {c:+.2f}%，變動不大")
            else:
                parts.append(f"今日{'上漲' if c > 0 else '下跌'} {abs(c):.2f}%"
                             + ("，波動劇烈" if abs(c) >= 3 else "，波動偏大"))
        trend = _kc_trend_note(item.get("kc"))
        if trend:
            parts.append(trend)
        notes[name] = parts

    return notes


def _commodity_commentary(cm) -> str:
    """原物料+加密總評（相容舊介面；v14 儀表板改逐檔顯示 _commodity_notes），順序＝漲跌幅降冪"""
    if isinstance(cm, dict):
        cm_list = sorted(cm.values(), key=lambda x: x.get("change_pct") or -999, reverse=True)
    else:
        cm_list = list(cm)
    notes = _commodity_notes(cm_list)
    parts = [s for i in cm_list for s in notes.get(i["name"], [])]
    return "<br>".join(p + "。" for p in parts) if parts else "原物料整體變動不大，市場觀望。"


def _taiwan_commentary(tw: dict) -> str:
    """根據三大法人數據生成解釋"""
    if not tw:
        return ""
    parts = []
    f_yi = tw.get("foreign_yi", 0)
    i_yi = tw.get("inv_trust_yi", 0)
    d_yi = tw.get("dealer_yi", 0)
    t_yi = tw.get("total_yi", 0)

    # 合計方向
    if t_yi > 50:
        parts.append(f"三大法人合計買超 {t_yi:.1f} 億元，資金淨流入台股，多方氣勢強")
    elif t_yi > 0:
        parts.append(f"三大法人合計小幅買超 {t_yi:.1f} 億元")
    elif t_yi > -50:
        parts.append(f"三大法人合計小幅賣超 {abs(t_yi):.1f} 億元")
    elif t_yi > -200:
        parts.append(f"三大法人合計賣超 {abs(t_yi):.1f} 億元，資金持續流出")
    else:
        parts.append(f"三大法人大幅賣超 {abs(t_yi):.1f} 億元，市場承受沉重賣壓")

    # 外資動向（通常是主力）
    if abs(f_yi) > 100:
        direction = "買超" if f_yi > 0 else "賣超"
        parts.append(f"外資單日{direction} {abs(f_yi):.1f} 億元，為今日主要{'推升' if f_yi > 0 else '壓抑'}力量")
    elif abs(f_yi) > 30:
        direction = "買超" if f_yi > 0 else "賣超"
        parts.append(f"外資{direction} {abs(f_yi):.1f} 億元")

    # 投信動向（反映內資法人看法）
    if abs(i_yi) > 20:
        direction = "買超" if i_yi > 0 else "賣超"
        signal = "內資法人持續佈局" if i_yi > 0 else "內資法人減碼"
        parts.append(f"投信{direction} {abs(i_yi):.1f} 億元，{signal}")

    # 外資 vs 投信 背離
    if f_yi < -50 and i_yi > 10:
        parts.append("外資賣、投信買，內外資出現背離，關注後續誰主導行情")
    elif f_yi > 50 and i_yi < -10:
        parts.append("外資買、投信賣，法人態度分歧")

    return "<br>".join(p + "。" for p in parts) if parts else ""


def _index_commentary(indices: list) -> str:
    """根據全球股市漲跌生成解釋"""
    non_vix = [i for i in indices if not i.get("is_vix")]
    if not non_vix:
        return ""
    parts = []

    valid = [i for i in non_vix if i.get("change_pct") is not None]
    if not valid:
        return ""

    best  = max(valid, key=lambda x: x["change_pct"])
    worst = min(valid, key=lambda x: x["change_pct"])

    # 整體氛圍
    up_count   = sum(1 for i in valid if i["change_pct"] > 0)
    down_count = sum(1 for i in valid if i["change_pct"] < 0)
    total      = len(valid)

    if up_count >= total * 0.8:
        parts.append(f"全球股市普漲，{up_count}/{total} 大市場上揚，風險偏好回升")
    elif down_count >= total * 0.8:
        parts.append(f"全球股市齊跌，{down_count}/{total} 大市場收跌，避險情緒主導")
    elif up_count > down_count:
        parts.append(f"股市多頭略占優勢（{up_count} 漲 / {down_count} 跌）")
    else:
        parts.append(f"股市偏弱（{down_count} 跌 / {up_count} 漲）")

    # 最強 / 最弱
    if best["change_pct"] > 0.5:
        parts.append(f"領漲：{best['name']} {best['change_pct']:+.2f}%")
    if worst["change_pct"] < -0.5:
        parts.append(f"領跌：{worst['name']} {worst['change_pct']:+.2f}%")

    # 台股
    taiex = next((i for i in valid if "TAIEX" in i["name"]), None)
    if taiex and taiex.get("change_pct") is not None:
        c = taiex["change_pct"]
        if c < -2:
            parts.append(f"台股重挫 {c:.2f}%，需留意外資動向與半導體類股壓力")
        elif c < -1:
            parts.append(f"台股下跌 {c:.2f}%，表現弱於全球均值")
        elif c > 2:
            parts.append(f"台股強漲 {c:.2f}%，表現明顯優於全球")
        elif c > 0.5:
            parts.append(f"台股上漲 {c:.2f}%，跟隨全球多頭")

    # US vs Asia 背離
    sp = next((i for i in valid if "S&P 500" in i["name"]), None)
    nk = next((i for i in valid if "Nikkei" in i["name"] or "日經" in i["name"]), None)
    if sp and nk and sp.get("change_pct") is not None and nk.get("change_pct") is not None:
        diff = sp["change_pct"] - nk["change_pct"]
        if diff > 2:
            parts.append("美股明顯強於亞股，資金偏向美國市場")
        elif diff < -2:
            parts.append("亞股相對強勢，美股承壓")

    return "<br>".join(p + "。" for p in parts) if parts else ""


def _calendar_commentary(cal: list) -> str:
    """根據本週經濟日曆生成總結，已公布事件逐項解讀"""
    if not cal:
        return ""
    parts = []

    published = [e for e in cal if e.get("published")]
    pending   = [e for e in cal if not e.get("published") and not e.get("is_past")]
    past_unconfirmed = [e for e in cal if e.get("is_past")]

    # ── 已公布：逐項解讀 ──
    for e in published:
        title = e.get("title", "")
        actual = e.get("actual", "")
        forecast = e.get("forecast", "—")
        bi = e.get("beat_indicator", "")
        title_l = title.lower()

        try:
            act_num = float(actual.replace("%","").replace("K","").replace(",","").strip())
            fc_num  = float(forecast.replace("%","").replace("K","").replace(",","").strip()) if forecast != "—" else None
        except:
            act_num = None; fc_num = None

        # 反向指標（數字越低越好）：▼=優於預期，▲=遜於預期
        # 同時含中英文關鍵字（標題經 _translate_cal_title 後可能已轉中文）
        INVERSE_INDICATORS = (
            # 英文（FF/TV 原始）
            "jobless claims", "initial claims", "continuing claims",
            "unemployment rate",
            "cpi", "inflation rate", "core inflation",
            "pce", "ppi",
            # 中文（_translate_cal_title 翻譯後）
            "失業金", "失業救濟", "失業率",
            "通膨", "核心 cpi",
        )
        is_inverse = any(k in title_l for k in INVERSE_INDICATORS)
        if is_inverse:
            beat_word = "優於預期" if bi == "▼" else ("遜於預期" if bi == "▲" else "符合預期")
        else:
            beat_word = "優於預期" if bi == "▲" else ("遜於預期" if bi == "▼" else "符合預期")
        unit = "%" if "%" in actual else ""

        if "ism services" in title_l or "non manufacturing pmi" in title_l:
            trend = "服務業景氣擴張（>50）" if act_num and act_num > 50 else "服務業景氣收縮（<50）"
            parts.append(f"ISM 服務業 PMI {actual}（{beat_word}，預期 {forecast}），{trend}，{'需注意新訂單與就業分項走向' if bi == '▼' else '支撐美國服務業佔比 80% 的 GDP'}")
        elif "cpi" in title_l or "inflation rate" in title_l or "core inflation" in title_l:
            parts.append(f"{title} 實際 {actual}（{beat_word}，預期 {forecast}），{'通膨高於預期，Fed 降息壓力增大' if bi == '▲' else ('通膨降溫，市場降息預期升溫' if bi == '▼' else '通膨符合 Fed 預測路徑')}")
        elif "pce" in title_l:
            parts.append(f"{title} {actual}（{beat_word}，預期 {forecast}），{'PCE 為 Fed 核心通膨指標，高於預期將延後降息時程' if bi == '▲' else 'PCE 回落支撐 Fed 降息預期'}")
        elif "gdp" in title_l:
            parts.append(f"GDP {actual}（{beat_word}，預期 {forecast}），{'經濟成長動能優於市場預期' if bi == '▲' else '經濟成長放緩，衰退疑慮升溫'}")
        elif "durable goods" in title_l:
            parts.append(f"耐久財訂單 {actual}（{beat_word}，預期 {forecast}），{'製造業資本支出需求增強' if bi == '▲' else '企業資本投資趨保守'}")
        elif "jobless claims" in title_l or "initial claims" in title_l:
            parts.append(f"首次申請失業救濟金 {actual}（{beat_word}，預期 {forecast}），{'申請人數增加，勞動市場出現鬆弛' if bi == '▲' else '勞動市場仍緊俏，支撐消費'}")
        elif "personal income" in title_l:
            parts.append(f"個人收入 {actual}（{beat_word}，預期 {forecast}），{'薪資成長支撐消費動能' if bi == '▲' else '薪資增速放緩，消費潛力承壓'}")
        elif "personal spending" in title_l:
            parts.append(f"個人支出 {actual}（{beat_word}，預期 {forecast}），{'消費擴張是美國 GDP 最大支柱' if bi == '▲' else '消費降溫，需觀察信心指標'}")
        elif "ppi" in title_l:
            parts.append(f"PPI {actual}（{beat_word}，預期 {forecast}），{'生產者物價上漲，通膨上游壓力升溫' if bi == '▲' else '上游通膨壓力緩解，有利終端物價穩定'}")
        elif "consumer confidence" in title_l or "michigan" in title_l:
            parts.append(f"{title} {actual}（{beat_word}，預期 {forecast}），{'消費信心回升，支撐零售與服務業需求' if bi == '▲' else '消費信心走弱，留意未來消費支出'}")
        elif "retail sales" in title_l:
            parts.append(f"零售銷售 {actual}（{beat_word}，預期 {forecast}），{'消費端仍有活力' if bi == '▲' else '消費降溫，需關注信心指標'}")
        elif beat_word != "符合預期":
            parts.append(f"{title} {actual}（{beat_word}，預期 {forecast}）")

    # ── 未確認（時間已過但無資料）──
    if past_unconfirmed:
        items = "、".join(e["title"] for e in past_unconfirmed[:2])
        parts.append(f"⚠️ 待確認：{items}（時間已過，尚未取得實際值）")

    # ── 本週待公布重點 ──
    KEY_KEYWORDS = ["cpi","pce","gdp","payroll","nonfarm","jobless","pmi","ppi","consumer confidence","michigan","retail"]
    key_pending = [e for e in pending if any(k in e.get("title","").lower() for k in KEY_KEYWORDS)]
    if key_pending:
        upcoming = "、".join(e["title"] for e in key_pending[:4])
        parts.append(f"本週待公布重點：{upcoming}")

    return "<br>".join(p + "。" for p in parts) if parts else ""


# ============================================================
# 各區塊抓取函式
# ============================================================

def fetch_fx_data() -> dict:
    """抓匯率，全部從 TWD 視角呈現（X/TWD），DXY 保留為錨指標。

    精確算法：
      X/TWD_today = USD/TWD_today / (USD/X)_today        (usd_base)
      X/TWD_today = (X/USD)_today × USD/TWD_today        (quote_base)
    再用 today / prev_close 各自值算 change_pct，避免 log-linear 近似誤差。

    日 K（v14，取代 v13 近一月 sparkline）：每檔抓 2y 日線 OHLC，**用與現價相同的交叉公式**逐日換算成
    X/TWD（不是直接畫 USD/X 原始序列，否則方向會相反、幅度也不對）：
      開＝兩邊開盤交叉、收＝兩邊收盤交叉；高／低＝{開、收、高×高、低×低} 四個交叉值的最大／最小
      （兩邊高低點未必同時發生，嚴格的交叉高低無法由日線還原，此為近似；DXY、USD/TWD 用原始 OHLC）。
    只取兩邊都有報價的交易日。⚠️ Yahoo 的 CNY=X 約 3/4 日子開高低收同價，CNY/TWD 的 K 棒因此偏細。
    """
    from concurrent.futures import ThreadPoolExecutor

    # Step 1：先取 USD/TWD spot + prev（其他換算都要用）
    twd_q = _get_quote("TWD=X")
    usdtwd_now  = twd_q["price"]
    usdtwd_prev = twd_q["prev_close"]

    # Step 1b：並行抓所有 2y 日線 OHLC（含 USD/TWD 自己，交叉換算的分子/分母都要）
    _tickers = {t for _, t, _, _ in FX_TICKERS} | {"TWD=X"}
    with ThreadPoolExecutor(max_workers=len(_tickers)) as _ex:
        _futs = {t: _ex.submit(_get_ohlc, t, "2y") for t in _tickers}
        ohlc = {t: f.result() for t, f in _futs.items()}
    usd_rows = ohlc.get("TWD=X", [])

    def _rows_for(ticker, mode):
        """依 mode 用與現價相同的公式，逐交易日換算 X/TWD 的 OHLC"""
        if mode == "dxy":
            return ohlc.get(ticker, [])
        if mode == "usd_twd":
            return usd_rows
        um    = {r["d"]: r for r in usd_rows}
        cross = (lambda x, u: u / x) if mode == "usd_base" else (lambda x, u: x * u)
        out = []
        for r in ohlc.get(ticker, []):
            u = um.get(r["d"])                      # 只取兩邊都有報價的交易日
            if not u or not all((r["o"], r["h"], r["l"], r["c"])):
                continue
            o, c   = cross(r["o"], u["o"]), cross(r["c"], u["c"])
            e1, e2 = cross(r["h"], u["h"]), cross(r["l"], u["l"])
            out.append({"d": r["d"], "o": o, "c": c,
                        "h": max(o, c, e1, e2), "l": min(o, c, e1, e2)})
        return out

    results = []
    for name, ticker, dec, mode in FX_TICKERS:
        if mode == "dxy":
            q = _get_quote(ticker)
            price   = q["price"]
            chg_pct = q["change_pct"]

        elif mode == "usd_twd":
            price   = usdtwd_now
            chg_pct = twd_q["change_pct"]

        else:
            q = _get_quote(ticker)
            now, prev = q["price"], q["prev_close"]
            if now is None or prev is None or usdtwd_now is None or usdtwd_prev is None:
                price, chg_pct = None, None
            else:
                if mode == "usd_base":     # ticker 是 USD/X
                    x_twd_now  = usdtwd_now  / now
                    x_twd_prev = usdtwd_prev / prev
                else:                      # quote_base：ticker 是 X/USD
                    x_twd_now  = now  * usdtwd_now
                    x_twd_prev = prev * usdtwd_prev
                price   = round(x_twd_now, 6)
                chg_pct = round((x_twd_now - x_twd_prev) / x_twd_prev * 100, 2) if x_twd_prev else None

        results.append({
            "name": name,
            "price": price,
            "price_fmt": _fmt(price, dec) if price is not None else "N/A",
            "change_pct": chg_pct,
            "kc": _build_kchart(_rows_for(ticker, mode), dec=dec),
        })

    notes = _fx_notes(results)
    for r in results:
        r["note"] = notes.get(r["name"], "")

    return {
        "items": results,
        "commentary": _fx_commentary(results),
    }


def fetch_yield_curve() -> dict:
    """從 FRED 抓殖利率 + 生成解釋"""
    result = {}
    for label, fred_id in YIELD_FRED_IDS:
        rows = _get_fred_csv(fred_id, n_rows=5)
        if len(rows) >= 2:
            curr = rows[-1][1]
            prev = rows[-2][1]
            chg_bps = round((curr - prev) * 100, 1)
            result[label] = {"yield": round(curr, 3), "change_bps": chg_bps, "date": rows[-1][0]}
        elif len(rows) == 1:
            result[label] = {"yield": round(rows[0][1], 3), "change_bps": 0, "date": rows[0][0]}
        else:
            result[label] = {"yield": None, "change_bps": None, "date": None}

    y10 = result.get("10Y", {}).get("yield")
    y2  = result.get("2Y",  {}).get("yield")
    result["spread_10y_2y"] = round((y10 - y2) * 100, 0) if y10 and y2 else None
    result["commentary"] = _yield_commentary(result)
    return result


def fetch_index_data() -> list:
    """抓指數（固定地區順序），每檔附近 3 個月日 K＋一句解說（v19）；VIX 獨立置底（is_vix）"""
    from concurrent.futures import ThreadPoolExecutor
    k_syms = [t for _, t, _ in INDEX_TICKERS if t not in INDEX_TECH_TICKERS]
    with ThreadPoolExecutor(max_workers=len(k_syms)) as ex:
        futs = {t: ex.submit(_get_ohlc, t, "2y") for t in k_syms}
        ohlc = {t: f.result() for t, f in futs.items()}

    results = []
    for name, ticker, flag in INDEX_TICKERS:
        q = _get_quote(ticker)
        kc = _build_kchart(ohlc[ticker], dec=0 if (q["price"] or 0) >= 1000 else 2) if ticker in ohlc else None
        c = q["change_pct"]
        day = "" if c is None else (f"今日 {c:+.2f}%" + ("，跌幅偏大" if c <= -1.5 else "，漲幅偏大" if c >= 1.5 else ""))
        note = "；".join(x for x in (day, _kc_trend_note(kc)) if x)
        results.append({
            "name": name, "flag": flag, "ticker": ticker,
            "price": q["price"],
            "price_fmt": _fmt(q["price"]),
            "change_pct": c,
            "kc": kc,
            "note": note + "。" if note else "",
        })

    vix_q = _get_quote(VIX_TICKER)
    results.append({
        "name": "VIX", "flag": "📉",
        "price": vix_q["price"],
        "price_fmt": _fmt(vix_q["price"]),
        "change_pct": vix_q["change_pct"],
        "is_vix": True,
    })
    return results


COMMODITY_UNITS = {"WTI 原油": "/桶", "布蘭特原油": "/桶", "天然氣": "/MMBtu",
                   "黃金": "/盎司", "白銀": "/盎司", "銅": "/磅"}


def fetch_commodity_data() -> dict:
    """抓原物料現價＋日 K。

    v14：每檔一張日 K（近 3 個月），排列固定為 COMMODITY_TICKERS 順序（能源 → 金屬），
    不再依漲跌幅排序——圖卡每天換位置會很難對照。
    """
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=len(COMMODITY_TICKERS)) as ex:
        futs = {t: ex.submit(_get_ohlc, t, "2y") for _, t, _, _ in COMMODITY_TICKERS}
        ohlc = {t: f.result() for t, f in futs.items()}

    results = []
    for name, ticker, dec, sym in COMMODITY_TICKERS:
        q = _get_quote(ticker)
        results.append({
            "name": name, "symbol": sym, "unit": COMMODITY_UNITS.get(name, ""),
            "price": q["price"],
            "price_fmt": _fmt(q["price"], dec),
            "change_pct": q["change_pct"],
            "kc": _build_kchart(ohlc.get(ticker, []), dec=dec),
        })

    return {
        "items": results,
        "commentary": _commodity_commentary(results),
    }


def fetch_crypto_data() -> list:
    """加密貨幣現價（Binance，失敗退 Yahoo）＋日 K（Yahoo {名}-USD）。

    加密貨幣 24 小時交易、週末也有 K，近 3 個月取 90 根（日曆日）；均線窗同樣以「根」計。
    """
    from concurrent.futures import ThreadPoolExecutor
    results = _fetch_crypto_spot()
    decs = {"BTC": 0, "ETH": 2, "SOL": 2}
    with ThreadPoolExecutor(max_workers=max(len(results), 1)) as ex:
        futs = {r["name"]: ex.submit(_get_ohlc, f"{r['name']}-USD", "2y") for r in results}
        for r in results:
            r["kc"] = _build_kchart(futs[r["name"]].result(), dec=decs.get(r["name"], 2), n_show=90)
    return results


def _fetch_crypto_spot() -> list:
    """從 Binance 抓加密貨幣（免費、無需 Key、24h 即時變動）
    端點：GET https://api.binance.com/api/v3/ticker/24hr?symbols=["BTCUSDT","ETHUSDT","SOLUSDT"]
    """
    BINANCE_SYMBOLS = [
        ("BTC", "BTCUSDT", 0),
        ("ETH", "ETHUSDT", 2),
        ("SOL", "SOLUSDT", 2),
    ]
    try:
        import json as _json
        syms = _json.dumps([s[1] for s in BINANCE_SYMBOLS], separators=(',', ':'))
        url  = f"https://api.binance.com/api/v3/ticker/24hr?symbols={requests.utils.quote(syms)}"
        resp = requests.get(url, headers={"Accept": "application/json"}, timeout=10)
        data = {item["symbol"]: item for item in resp.json()}

        results = []
        for name, sym, dec in BINANCE_SYMBOLS:
            item       = data.get(sym, {})
            price      = float(item["lastPrice"])      if item.get("lastPrice")      else None
            change_pct = float(item["priceChangePercent"]) if item.get("priceChangePercent") else None
            vol        = float(item.get("volume", 0)) * price if price else 0
            results.append({
                "name": name, "symbol": "$",
                "price":      round(price, dec)      if price      else None,
                "price_fmt":  _fmt(price, dec)       if price      else "N/A",
                "change_pct": round(change_pct, 2)   if change_pct else None,
                "volume_24h": vol,
                "source":     "binance",
            })
        return results

    except Exception as e:
        logger.warning(f"Binance failed: {e}, falling back to yfinance")
        fallback_tickers = [("BTC", "BTC-USD", 0), ("ETH", "ETH-USD", 2), ("SOL", "SOL-USD", 2)]
        results = []
        for name, ticker, dec in fallback_tickers:
            q = _get_quote(ticker)
            results.append({
                "name": name, "symbol": "$",
                "price":      q["price"],
                "price_fmt":  _fmt(q["price"], dec),
                "change_pct": q["change_pct"],
                "source":     "yfinance_fallback",
            })
        return results


# ── 其他風險先行指標（v18）：讀法與 VIX 相同，數字越高越緊張 ───────────────────────────
# 取代 v16 的「VIX 期限結構」（Jeff：看不懂）與「台指選擇權 P/C」（Jeff：感覺還好）。
RISK_DEFS = {
    # v19：VIX 也改用同一套儀表（與 MOVE 並排），分區沿用舊 VIX gauge 的 15／20／30
    "vix":   {"icon": "📉", "name": "VIX", "sub": "美股恐慌指數（S&P 500 選擇權隱含波動率）",
              "unit": "", "dec": 2, "scale": (10, 50),
              "zones": [(15, "平靜", "#22c55e"), (20, "正常", "#eab308"), (30, "緊張", "#f97316"), (None, "恐慌", "#ef4444")]},
    "twvix": {"icon": "🇹🇼", "name": "台指 VIX", "sub": "台股恐慌指數（期交所臺指選擇權波動率指數）",
              "unit": "", "dec": 2, "scale": (10, 50),
              "zones": [(18, "平靜", "#22c55e"), (25, "正常", "#eab308"), (35, "緊張", "#f97316"), (None, "恐慌", "#ef4444")]},
    "move":  {"icon": "🏦", "name": "MOVE", "sub": "美債恐慌指數（美國公債隱含波動率，債市版 VIX）",
              "unit": "", "dec": 1, "scale": (50, 200),
              "zones": [(80, "平靜", "#22c55e"), (100, "正常", "#eab308"), (130, "緊張", "#f97316"), (None, "恐慌", "#ef4444")]},
    "hyoas": {"icon": "💳", "name": "高收益債利差", "sub": "信用風險溫度計（美國垃圾債減公債殖利率，衰退前常先擴大）",
              "unit": "%", "dec": 2, "scale": (2, 10),
              "zones": [(3.5, "極低（市場樂觀）", "#22c55e"), (5, "正常", "#eab308"), (7, "緊張", "#f97316"), (None, "危機", "#ef4444")]},
}


def _build_riskchart(series: list, zones: list, dec: int = 2, n_show: int = 63,
                     W: int = 600, H: int = 190, avg: float = None) -> dict:
    """情緒指標近 3 個月走勢（v20，像素座標 viewBox、模板等比縮放）。

    底色＝分區（平靜／正常／緊張／恐慌，與狀態標籤同色）、灰虛線＝分區門檻（右側刻度）、
    金色虛線＝近 1 年均值。值域貼齊資料，但會延伸到上方／下方最近的門檻，看得出離下一區多遠。
    取代 v19 的 risk-spark（viewBox 0 0 100 30＋preserveAspectRatio=none 硬拉滿寬、沒有刻度與門檻，
    Jeff：「下面的線條很沒有意義」）。
    """
    import math
    win = series[-n_show:]
    if len(win) < 2:
        return {}
    vals = [v for _, v in win]
    n = len(vals)
    PL, PR, PT, PB = 4, 46, 8, 18
    px2, ph = W - PR, H - PT - PB
    slot = (px2 - PL) / n
    lo_v, hi_v = min(vals), max(vals)
    span = hi_v - lo_v
    pad = span * 0.08 if span > 0 else max(abs(hi_v) * 0.05, 1.0)
    d_lo, d_hi = lo_v - pad, hi_v + pad
    ths = sorted(t for t, _, _ in zones if t is not None)
    up = [t for t in ths if t > hi_v]
    if up and up[0] <= hi_v * 1.35:
        d_hi = max(d_hi, up[0] + (up[0] - d_lo) * 0.05)
    dn = [t for t in ths if t < lo_v]
    if dn and dn[-1] >= lo_v * 0.75:
        d_lo = min(d_lo, dn[-1] - (d_hi - dn[-1]) * 0.05)
    if avg is not None and d_lo < avg * 1.25 and avg * 0.75 < d_hi:     # 均值不遠就納入值域
        d_lo, d_hi = min(d_lo, avg - pad * 0.5), max(d_hi, avg + pad * 0.5)
    d_lo = max(d_lo, 0.0)
    rng = d_hi - d_lo

    def _y(v):
        return round(PT + (d_hi - v) / rng * ph, 1)

    def _x(i):
        return round(PL + (i + 0.5) * slot, 1)

    bands, prev = [], -math.inf
    for t, lab, col in zones:
        top_v = math.inf if t is None else t
        a, b = max(prev, d_lo), min(top_v, d_hi)
        if b > a:
            y1, y2 = _y(b), _y(a)
            bands.append({"y": y1, "h": round(y2 - y1, 1), "color": col, "label": lab,
                          "show": y2 - y1 >= 16, "ly": round(y1 + 12, 1)})
        prev = top_v
    last = vals[-1]
    last_col = zones[-1][2]
    for t, _, col in zones:
        if t is not None and last < t:
            last_col = col
            break
    last_y = _y(last)
    lab_y = min(max(last_y, PT + 7.5), PT + ph - 7.5)
    lines = [{"y": _y(t), "label": f"{t:g}", "hide": abs(_y(t) - lab_y) < 11}   # 與末值色塊重疊的刻度隱藏
             for t in ths if d_lo < t < d_hi]

    def _dlab(ds):
        return f"{int(ds[5:7])}/{int(ds[8:10])}"

    idxs = sorted({round(k * (n - 1) / 4) for k in range(5)})
    ticks = []
    for j, i in enumerate(idxs):
        x, anchor = ((PL, "start") if j == 0 else (px2, "end") if j == len(idxs) - 1 else (_x(i), "middle"))
        ticks.append({"x": x, "label": _dlab(win[i][0]), "anchor": anchor})
    return {
        "W": W, "H": H, "pl": PL, "px2": px2, "pt": PT, "ph": ph,
        "bands": bands, "lines": lines, "ticks": ticks,
        "points": " ".join(f"{_x(i)},{_y(v)}" for i, v in enumerate(vals)),
        "last_x": _x(n - 1), "last_y": last_y, "last_lab_y": lab_y,
        "last_fmt": f"{last:,.{dec}f}", "last_color": last_col,
        "avg_y": _y(avg) if avg is not None and d_lo <= avg <= d_hi else None,
        "hits": [{"x": round(PL + i * slot, 1), "w": round(slot, 1), "tip": f"{_dlab(ds)}　{v:,.{dec}f}"}
                 for i, (ds, v) in enumerate(win)],
    }


def _risk_gauge(key: str, series: list) -> dict:
    """series：[(YYYY-MM-DD, 值), ...] 舊→新（最多近 1 年）→ 狀態標籤＋近 3 個月分區走勢圖＋判讀數字
    （近 1 週變化、近 1 年分位、近 1 年均值；資料不足 1 年時改標實際月數）"""
    d = RISK_DEFS[key]
    series = [(ds, v) for ds, v in series if v is not None]
    if not series:
        return {}
    last = series[-1][1]
    prev = series[-2][1] if len(series) >= 2 else None
    lo, hi = d["scale"]
    label, color = d["zones"][-1][1], d["zones"][-1][2]
    for th, lab, col in d["zones"]:
        if th is not None and last < th:
            label, color = lab, col
            break
    pct = lambda v: round(max(0.0, min(100.0, (v - lo) / (hi - lo) * 100)), 1)
    stops, start = [], 0.0
    for th, _, col in d["zones"]:
        stop = 100.0 if th is None else pct(th)
        stops.append(f"{col} {start}%, {col} {stop}%")
        start = stop
    ticks = [{"pos": 0, "label": f"{lo:g}", "a": "start"}]
    ticks += [{"pos": pct(th), "label": f"{th:g}", "a": "mid"} for th, _, _ in d["zones"] if th is not None]
    ticks.append({"pos": 100, "label": f"{hi:g}{d['unit']}", "a": "end"})
    win = series[-63:]                           # 走勢圖：近 3 個月
    yv = [v for _, v in series[-252:]]           # 分位與均值：近 1 年
    avg = sum(yv) / len(yv)
    pctl = round(sum(1 for v in yv if v <= last) / len(yv) * 100)
    wk = series[-6][1] if len(series) >= 6 else None
    dec = d["dec"]
    ld = series[-1][0]
    return {
        "key": key, "icon": d["icon"], "name": d["name"], "sub": d["sub"], "unit": d["unit"],
        "value": last, "value_fmt": f"{last:,.{dec}f}",
        "chg": None if prev is None else round(last - prev, dec),
        "chg_fmt": "" if prev is None else f"{last - prev:+.{dec}f}",
        "label": label, "color": color, "pos": pct(last),
        "gradient": "linear-gradient(to right, " + ", ".join(stops) + ")",
        "ticks": ticks,
        "chart": _build_riskchart(series, d["zones"], dec, n_show=63, avg=avg),
        "lo": f"{min(v for _, v in win):,.{dec}f}", "hi": f"{max(v for _, v in win):,.{dec}f}",
        "wk_chg": None if wk is None else round(last - wk, dec),
        "wk_chg_fmt": "" if wk is None else f"{last - wk:+.{dec}f}",
        "pctl": pctl, "pctl_lbl": "偏高" if pctl >= 80 else ("偏低" if pctl <= 20 else "居中"),
        "span_lbl": "近 1 年" if len(yv) >= 200 else f"近 {max(1, round(len(yv) / 21))} 個月",
        "avg_fmt": f"{avg:,.{dec}f}",
        "date": f"{int(ld[5:7])}/{int(ld[8:10])}",
    }


def _tw_vix_official(months: int = 4) -> dict:
    """來源①｜期交所臺指選擇權波動率指數：每月一個 Big5 文字檔（log2data/YYYYMMnew.txt），取收盤欄。
    v20：並行抓近 4 個月畫 3 個月走勢；期交所只保留約 4 個月，更早的月份檔會被轉址（302），故分位只能算近 4 個月"""
    from concurrent.futures import ThreadPoolExecutor
    mons = [datetime.now(TAIPEI_TZ).date().replace(day=1)]
    for _ in range(months - 1):
        mons.append((mons[-1] - timedelta(days=1)).replace(day=1))

    def _one(f):
        part = {}
        try:
            url = f"https://www.taifex.com.tw/file/taifex/Dailydownload/vix/log2data/{f:%Y%m}new.txt"
            resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=12, allow_redirects=False)
            if resp.status_code != 200:
                return part
            for line in resp.content.decode("big5", errors="replace").splitlines():
                c = line.split()
                if len(c) >= 3 and re.fullmatch(r"\d{8}", c[0]):
                    part[f"{c[0][:4]}-{c[0][4:6]}-{c[0][6:]}"] = float(c[2])
        except Exception as e:
            logger.warning(f"台指 VIX {f:%Y%m} failed: {e}")
        return part

    out = {}
    with ThreadPoolExecutor(max_workers=len(mons)) as ex:
        for part in ex.map(_one, mons):
            out.update(part)
    return out


# ── 台指 VIX 自動備援（2026/12/25）──────────────────────────────────────────────
# 期交所官網開始對自動抓取要求人機驗證（403），官方 VIX 檔可能隨時拿不到。
# 備援＝用臺指選擇權（TXO）結算價依 VIX 公式自行推算；2026/9/22–12/24 共 63 日對照官方值：
# 平均誤差 0.10 點、最大 0.99 點（不含 11/24：官方檔 26.18，前後日為 55.36／58.38，疑為官方檔異常）。
def _txo_expiry(ym: str) -> date:
    """TXO 月契約到期日＝到期月第三個週三（遇假日順延 1–2 天，影響可忽略）"""
    return _third_wed(int(ym[:4]), int(ym[4:6]))


def _txo_variance(chain: dict, days: int, rate: float = 0.017):
    """單一到期月的模型無關變異數（Cboe VIX 公式）→ (年化變異數, 年期)；履約價不足回 None"""
    import math
    T = days / 365
    both = sorted(k for k, v in chain.items() if len(v) == 2)
    if len(both) < 8:
        return None
    k_atm = min(both, key=lambda k: abs(chain[k]["c"] - chain[k]["p"]))
    fwd = k_atm + math.exp(rate * T) * (chain[k_atm]["c"] - chain[k_atm]["p"])
    below = [k for k in both if k <= fwd]
    if not below:
        return None
    k0 = max(below)
    q = {k0: (chain[k0]["c"] + chain[k0]["p"]) / 2}
    for k, v in chain.items():                      # 價外：低於 K0 取賣權、高於 K0 取買權
        side = "p" if k < k0 else "c"
        if k != k0 and side in v:
            q[k] = v[side]
    ks, total = sorted(q), 0.0
    for i, k in enumerate(ks):
        lo, hi = ks[max(i - 1, 0)], ks[min(i + 1, len(ks) - 1)]
        dk = (hi - lo) / (2 if 0 < i < len(ks) - 1 else 1)
        total += dk / k ** 2 * math.exp(rate * T) * q[k]
    return 2 / T * total - (fwd / k0 - 1) ** 2 / T, T


def _calc_tw_vix(rows, d: date):
    """rows：[(到期月碼, 履約價, 'c'/'p', 結算價)] → d 日的台指 VIX 推算值；資料不足或不合理回 None。
    取前後夾住 30 天的兩個月契約內插；最近月契約已超過 30 天時（剛結算完）只用最近月，回測最貼近官方。"""
    import math
    chains = {}
    for ym, k, side, px in rows:
        if len(ym) == 6 and px > 0:                 # 只用月契約（週契約碼為 YYYYMMWn／Fn）
            n = (_txo_expiry(ym) - d).days
            if n > 0:
                chains.setdefault(n, {}).setdefault(k, {})[side] = px
    near = max((n for n in chains if n <= 30), default=None)
    nxt  = min((n for n in chains if n > 30), default=None)
    if nxt is None:
        return None
    b = _txo_variance(chains[nxt], nxt)
    if not b:
        return None
    var = b[0]
    if near is not None:
        a = _txo_variance(chains[near], near)
        if not a:
            return None
        var = (a[1] * a[0] * (nxt - 30) + b[1] * b[0] * (30 - near)) / (nxt - near) * 365 / 30
    if var <= 0:
        return None
    v = round(100 * math.sqrt(var), 2)
    return v if 5 <= v <= 150 else None


def _tw_vix_openapi() -> dict:
    """來源②｜期交所官方 OpenAPI 每日選擇權行情（僅最新交易日）→ {日期: 推算值}"""
    r = requests.get("https://openapi.taifex.com.tw/v1/DailyMarketReportOpt", timeout=30)
    r.raise_for_status()
    rows, day = [], ""
    for x in r.json():
        if x.get("Contract") != "TXO" or x.get("TradingSession") != "一般":
            continue
        try:
            px = float(x["SettlementPrice"])
        except (KeyError, ValueError):
            continue
        day = x["Date"]
        rows.append((x["ContractMonth(Week)"].strip(), float(x["StrikePrice"]),
                     "c" if x["CallPut"] == "買權" else "p", px))
    if not rows:
        return {}
    d = datetime.strptime(day, "%Y%m%d").date()
    v = _calc_tw_vix(rows, d)
    return {d.isoformat(): v} if v else {}


def _tw_vix_finmind(days: list) -> dict:
    """來源③｜FinMind 臺指選擇權日行情（可補歷史缺日）→ {日期: 推算值}；休市或尚未公布的日子略過"""
    from concurrent.futures import ThreadPoolExecutor
    token = _finmind_token()

    def _one(ds):
        try:
            r = requests.get("https://api.finmindtrade.com/api/v4/data", timeout=25,
                             params={"dataset": "TaiwanOptionDaily", "data_id": "TXO",
                                     "start_date": ds, "end_date": ds},
                             headers={"Authorization": f"Bearer {token}"} if token else {})
            r.raise_for_status()
            rows = [(x["contract_date"], x["strike_price"], x["call_put"][0], x["settlement_price"])
                    for x in r.json().get("data", [])
                    if x["trading_session"] == "position" and x["date"] == ds]
            return ds, _calc_tw_vix(rows, date.fromisoformat(ds)) if rows else None
        except Exception as e:
            logger.warning(f"台指 VIX FinMind {ds} failed: {e}")
            return ds, None

    with ThreadPoolExecutor(max_workers=4) as ex:
        return {ds: v for ds, v in ex.map(_one, days) if v}


def _tw_vix_series(meta: dict = None) -> list:
    """台指 VIX 日序列（自動備援，不需人工切換）：
      ① 期交所官方 VIX 檔 → ② 官方 OpenAPI 選擇權行情推算 → ③ FinMind 補其餘缺日 → 全失敗時沿用已存歷史。
    每日值存 tw_vix_history.json（src＝official／calc，隨 runner 推送，本機與雲端共用）；官方恢復後自動蓋回推算值。
    meta 傳入 dict 時填入最新一筆的 src，供頁面標示。"""
    try:
        with open(TWVIX_HISTORY, encoding="utf-8") as f:
            hist = json.load(f)
    except Exception:
        hist = {}
    before = json.dumps(hist, sort_keys=True)
    today = datetime.now(TAIPEI_TZ).date()

    span = 14 if hist else 92                       # 平時只補近兩週缺日；歷史檔遺失時重建 3 個月

    def _missing():
        return [ds for ds in ((today - timedelta(days=i)).isoformat() for i in range(span, -1, -1))
                if ds not in hist and date.fromisoformat(ds).weekday() < 5]

    try:
        hist.update({ds: {"v": v, "src": "official"} for ds, v in _tw_vix_official().items()})
    except Exception as e:
        logger.warning(f"台指 VIX 官方檔 failed: {e}")
    if _missing():
        try:
            for ds, v in _tw_vix_openapi().items():
                hist.setdefault(ds, {"v": v, "src": "calc"})
        except Exception as e:
            logger.warning(f"台指 VIX OpenAPI failed: {e}")
        gaps = _missing()
        if gaps:
            for ds, v in _tw_vix_finmind(gaps).items():
                hist.setdefault(ds, {"v": v, "src": "calc"})
    if hist and json.dumps(hist, sort_keys=True) != before:
        try:
            with open(TWVIX_HISTORY, "w", encoding="utf-8") as f:
                f.write("{\n" + ",\n".join(f'"{k}": {json.dumps(hist[k])}' for k in sorted(hist)) + "\n}\n")
        except Exception as e:
            logger.warning(f"台指 VIX 歷史寫入失敗：{e}")
    if meta is not None and hist:
        meta["src"] = hist[max(hist)]["src"]
    return [(ds, hist[ds]["v"]) for ds in sorted(hist)]


def _move_series() -> list:
    """ICE BofA MOVE（Yahoo ^MOVE；Yahoo 名稱誤標為 Northern Trust，數值經 9/1＝77.88 比對無誤）。
    v20：抓 1 年（走勢圖畫近 3 個月，分位與均值用 1 年）"""
    return sorted(_get_history_raw("^MOVE", "1y").items())


def _hy_oas_series() -> list:
    """ICE BofA 美國高收益債 OAS（FRED BAMLH0A0HYM2，fredgraph.csv 帶 cosd 只取近 75 天，約 1–2 秒）"""
    start = (datetime.now(TAIPEI_TZ).date() - timedelta(days=75)).isoformat()
    try:
        # 不帶 Mozilla UA（FRED 會卡死到逾時，見 _get_fred_csv 註解）
        r = requests.get(f"https://fred.stlouisfed.org/graph/fredgraph.csv?id=BAMLH0A0HYM2&cosd={start}", timeout=20)
        out = []
        for line in r.text.strip().splitlines()[1:]:
            ds, _, v = line.partition(",")
            try:
                out.append((ds, float(v)))
            except ValueError:
                continue
        return out
    except Exception as e:
        logger.warning(f"HY OAS failed: {e}")
        return []


def _vix_series() -> list:
    return sorted(_get_history_raw(VIX_TICKER, "1y").items())     # v20：1 年（同 MOVE）


def _risk_note(g: dict, vix: float = None) -> str:
    """每個情緒儀表一句白話（放在儀表下方）"""
    k, v, lab = g["key"], g["value"], g["label"]
    if k == "vix":
        return (_sentiment_commentary(v, None).split("<br>")[0].rstrip("。") + "。") if v is not None else ""
    if k == "move":
        tail = ("美債波動劇烈，長天期利率大起大落，股債可能同跌" if v >= 130 else
                "美債波動偏高，利率路徑不確定性大，對成長股評價不利" if v >= 100 else
                "美債波動正常" if v >= 80 else "美債市場平靜，利率預期穩定")
        return f"MOVE {g['value_fmt']}（{lab}）：{tail}。"
    if k == "twvix":
        s = f"台指 VIX {g['value_fmt']}（{lab}）"
        if vix:
            gap = v - vix
            s += (f"，比美國 VIX 高 {gap:.1f} 點：台股恐慌明顯高於美股，多半是本土因素（外資賣超、權值股重挫）"
                  if gap >= 5 else
                  f"，比美國 VIX 低 {-gap:.1f} 點：台股情緒相對穩定" if gap <= -3 else
                  "，與美國 VIX 相近：台股情緒跟著美股走")
        return s + "。"
    return ""


def fetch_risk_gauges() -> list:
    """情緒儀表（v19）：全球區 VIX／MOVE、台股區台指 VIX；高收益債利差已依 Jeff 指示移除（_hy_oas_series 保留備用）"""
    out, tw_meta = [], {}
    for key, fn in (("vix", _vix_series), ("move", _move_series), ("twvix", lambda: _tw_vix_series(tw_meta))):
        try:
            g = _risk_gauge(key, fn())
            if g:
                out.append(g)
        except Exception as e:
            logger.warning(f"risk gauge {key} failed: {e}")
    vix = next((g["value"] for g in out if g["key"] == "vix"), None)
    for g in out:
        g["note"] = _risk_note(g, vix)
        if g["key"] == "twvix":
            g["src_lbl"] = f"{g['date']} 收盤｜" + ("期交所臺指選擇權波動率指數" if tw_meta.get("src") == "official"
                                                else "官方值暫缺，依選擇權結算價以 VIX 公式推算")
    return out


def _finmind_token() -> str:
    """FinMind token：環境變數 FINMIND_TOKEN → ~/.finmind_token（與個人基金腳本同一取用順序）"""
    t = os.environ.get("FINMIND_TOKEN", "").strip()
    if t:
        return t
    fp = os.path.expanduser("~/.finmind_token")
    try:
        return open(fp).read().strip() if os.path.exists(fp) else ""
    except Exception:
        return ""


def _chart_ticks(labels: list, PL: float, px2: float, slot: float, k: int = 4) -> list:
    n = len(labels)
    idxs = sorted({round(j * (n - 1) / k) for j in range(k + 1)})
    out = []
    for j, i in enumerate(idxs):
        if j == 0:
            out.append({"x": PL, "label": labels[i], "anchor": "start"})
        elif j == len(idxs) - 1:
            out.append({"x": px2, "label": labels[i], "anchor": "end"})
        else:
            out.append({"x": round(PL + (i + 0.5) * slot, 1), "label": labels[i], "anchor": "middle"})
    return out


def _build_tw_flow_chart(rows: list, W: int = 360, H: int = 150) -> dict:
    """每日三大法人買賣超（億元，v20）：外資／投信／自營商堆疊，買超由零軸往上（紅）、賣超往下（綠），
    顏色由亮到暗（不透明度 1／0.6／0.32）＝外資／投信／自營商；白線＝當日合計。rows 舊→新 {'d','f','t','dl','tot'}"""
    import math
    if not rows:
        return {}
    PL, PR, PT, PB = 4, 46, 8, 18
    px2, ph = W - PR, H - PT - PB
    n = len(rows)
    slot = (px2 - PL) / n
    bw = max(slot * 0.68, 1.0)
    comps = lambda r: (r["f"], r["t"], r["dl"])
    hi = max([sum(v for v in comps(r) if v > 0) for r in rows] + [0.0])
    lo = min([sum(v for v in comps(r) if v < 0) for r in rows] + [0.0])
    pad = (hi - lo) * 0.08 or 1.0
    hi, lo = hi + pad, lo - pad
    y = lambda v: round(PT + (hi - v) / (hi - lo) * ph, 1)
    bars = []
    for i, r in enumerate(rows):
        segs, up, dn = [], 0.0, 0.0
        for v, op in zip(comps(r), (1.0, 0.6, 0.32)):
            if v > 0:
                segs.append({"y": y(up + v), "h": round(y(up) - y(up + v), 1), "color": "#ef4444", "op": op})
                up += v
            elif v < 0:
                segs.append({"y": y(dn), "h": round(y(dn + v) - y(dn), 1), "color": "#22c55e", "op": op})
                dn += v
        bars.append({"x": round(PL + i * slot + (slot - bw) / 2, 1), "w": round(bw, 1), "segs": segs,
                     "net_y": y(r["tot"]),
                     "tip": f"{r['d']}　合計 {r['tot']:+,.1f} 億｜外資 {r['f']:+,.1f}／投信 {r['t']:+,.1f}／自營商 {r['dl']:+,.1f}"})
    step = _axis_step(lo, hi, 4)
    grid = [{"y": y(k * step), "label": f"{k * step:,.0f}", "zero": k == 0}
            for k in range(math.ceil(lo / step), math.floor(hi / step) + 1)]
    return {"W": W, "H": H, "pl": PL, "px2": px2, "pt": PT, "ph": ph,
            "bars": bars, "grid": grid, "ticks": _chart_ticks([r["d"] for r in rows], PL, px2, slot)}


def _build_tw_line_chart(rows: list, W: int = 360, H: int = 150) -> dict:
    """融資餘額折線（億元）。rows 舊→新 {'d','v'}"""
    import math
    if len(rows) < 2:
        return {}
    PL, PR, PT, PB = 4, 46, 8, 18
    px2, ph = W - PR, H - PT - PB
    n = len(rows)
    slot = (px2 - PL) / n
    vals = [r["v"] for r in rows]
    lo, hi = min(vals), max(vals)
    pad = (hi - lo) * 0.12 or hi * 0.01
    lo, hi = lo - pad, hi + pad
    y = lambda v: round(PT + (hi - v) / (hi - lo) * ph, 1)
    x = lambda i: round(PL + (i + 0.5) * slot, 1)
    pts = " ".join(f"{x(i)},{y(v)}" for i, v in enumerate(vals))
    step = _axis_step(lo, hi, 4)
    grid = [{"y": y(k * step), "label": f"{k * step:,.0f}"}
            for k in range(math.ceil(lo / step), math.floor(hi / step) + 1)]
    return {"W": W, "H": H, "pl": PL, "px2": px2, "pt": PT, "ph": ph,
            "points": pts, "area": f"{x(0)},{PT + ph} {pts} {x(n - 1)},{PT + ph}",
            "grid": grid, "ticks": _chart_ticks([r["d"] for r in rows], PL, px2, slot),
            "last_x": x(n - 1), "last_y": y(vals[-1]),
            "hits": [{"x": round(PL + i * slot, 1), "w": round(slot, 1), "tip": f"{r['d']}　{r['v']:,.0f} 億"}
                     for i, r in enumerate(rows)]}


def _tw_market_stats() -> dict:
    """台股（v18）：漲跌家數（上市＋上櫃）、上市融資餘額走勢圖（FinMind，近 40 個交易日）。
    v20：成交金額圖依 Jeff 指示換成每日三大法人買賣超（_tw_inst_flow），FMTQIK 只留來定位最近交易日。
    ⚠️ TWSE／TPEx 對海外 IP 可能封鎖（GitHub Actions 在美國）→ 與三大法人共用 taiwan_backup.json 容錯。"""
    out, hdr = {}, {"User-Agent": "Mozilla/5.0"}
    today = datetime.now(TAIPEI_TZ).date()
    first_this = today.replace(day=1)
    first_prev = (first_this - timedelta(days=1)).replace(day=1)
    num = lambda v: float(str(v).replace(",", "").strip() or 0)

    twse = {}
    for f in (first_prev, first_this):
        try:   # 上市：FMTQIK 每日成交（取交易日清單）
            r = requests.get(f"https://www.twse.com.tw/rwd/zh/afterTrading/FMTQIK?date={f:%Y%m%d}&response=json",
                             headers=hdr, timeout=8).json()
            for row in r.get("data", []) or []:
                yy, mm, dd = (int(z) for z in row[0].split("/"))
                twse[date(yy + 1911, mm, dd)] = num(row[2]) / 1e8
        except Exception as e:
            logger.warning(f"FMTQIK {f:%Y%m} failed: {e}")
    dref = max(twse) if twse else today

    try:   # 上市漲跌家數：MI_INDEX「漲跌證券數合計」取股票欄，括號內為漲停／跌停
        r = requests.get(f"https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX?date={dref:%Y%m%d}&type=MS&response=json",
                         headers=hdr, timeout=8).json()
        def _pair(v):
            mo = re.match(r"([\d,]+)(?:\((\d+)\))?", str(v).strip())
            return (int(mo.group(1).replace(",", "")), int(mo.group(2) or 0)) if mo else (0, 0)
        b = {}
        for t in r.get("tables", []) or []:
            if str(t.get("title", "")).startswith("漲跌證券數"):
                for row in t.get("data", []) or []:
                    if   str(row[0]).startswith("上漲"): b["adv"], b["lu"] = _pair(row[2])
                    elif str(row[0]).startswith("下跌"): b["dec"], b["ld"] = _pair(row[2])
                    elif str(row[0]).startswith("持平"): b["flat"] = _pair(row[2])[0]
        if b:
            out["breadth_twse"] = b
    except Exception as e:
        logger.warning(f"MI_INDEX 漲跌家數 failed: {e}")

    try:   # 上櫃漲跌家數：TPEx highlight
        r = requests.get(f"https://www.tpex.org.tw/www/zh-tw/afterTrading/highlight?date={dref:%Y/%m/%d}&response=json",
                         headers=hdr, timeout=8).json()
        t = (r.get("tables") or [{}])[0]
        idx = {k: i for i, k in enumerate(t.get("fields") or [])}
        row = (t.get("data") or [[]])[0]
        g = lambda k: int(num(row[idx[k]])) if k in idx and idx[k] < len(row) else 0
        if row:
            out["breadth_tpex"] = {"adv": g("上漲家數"), "lu": g("漲停家數"), "dec": g("下跌家數"),
                                   "ld": g("跌停家數"), "flat": g("平盤家數")}
    except Exception as e:
        logger.warning(f"TPEx highlight 漲跌家數 failed: {e}")

    try:   # 上市融資餘額：FinMind 全市場融資（一次取整段，免逐日打 MI_MARGN）
        tok = _finmind_token()
        r = requests.get("https://api.finmindtrade.com/api/v4/data",
                         params={"dataset": "TaiwanStockTotalMarginPurchaseShortSale",
                                 "start_date": (today - timedelta(days=75)).isoformat()},
                         headers={"Authorization": f"Bearer {tok}"} if tok else {}, timeout=15).json()
        rows = sorted((x for x in r.get("data", []) if x.get("name") == "MarginPurchaseMoney"),
                      key=lambda x: x["date"])[-40:]
        if rows:
            out["margin_chart"] = _build_tw_line_chart(
                [{"d": x["date"][5:].replace("-", "/"), "v": x["TodayBalance"] / 1e8} for x in rows])
            out["margin_last"] = {"date": rows[-1]["date"].replace("-", "/"),
                                  "yi": round(rows[-1]["TodayBalance"] / 1e8),
                                  "chg": round((rows[-1]["TodayBalance"] - rows[-1]["YesBalance"]) / 1e8, 1)}
    except Exception as e:
        logger.warning(f"FinMind 融資餘額 failed: {e}")

    return out


def _tw_inst_flow(latest: dict) -> dict:
    """每日三大法人買賣超（v20，近 20 個交易日；取代成交金額圖）：FinMind 全市場三大法人一次取整段，
    口徑同 BFI82U（外資＝外資及陸資不含外資自營商；自營商＝自行買賣＋避險＋外資自營商，10/27 實測四數字全對）。
    FinMind 收盤後要一段時間才有當日 → BFI82U（latest）若已是更新的交易日就補上當天。"""
    out = {}
    today = datetime.now(TAIPEI_TZ).date()
    try:
        tok = _finmind_token()
        r = requests.get("https://api.finmindtrade.com/api/v4/data",
                         params={"dataset": "TaiwanStockTotalInstitutionalInvestors",
                                 "start_date": (today - timedelta(days=45)).isoformat()},
                         headers={"Authorization": f"Bearer {tok}"} if tok else {}, timeout=15).json()
        key = {"Foreign_Investor": "f", "Investment_Trust": "t",
               "Dealer_self": "dl", "Dealer_Hedging": "dl", "Foreign_Dealer_Self": "dl"}
        days = {}
        for x in r.get("data", []):
            k = key.get(x.get("name"))
            if k:
                d = days.setdefault(x["date"], {"f": 0.0, "t": 0.0, "dl": 0.0})
                d[k] += (x.get("buy", 0) - x.get("sell", 0)) / 1e8
        ld = str(latest.get("date", ""))
        if len(ld) == 8 and f"{ld[:4]}-{ld[4:6]}-{ld[6:]}" not in days:
            days[f"{ld[:4]}-{ld[4:6]}-{ld[6:]}"] = {"f": latest["foreign"] / 1e8, "t": latest["inv_trust"] / 1e8,
                                                    "dl": latest["dealer"] / 1e8}
        keys = sorted(days)[-20:]
        for ds in keys:                          # 合計用原始值相加再四捨五入（先捨入再加會差 0.1，對不上 BFI82U）
            days[ds]["tot"] = days[ds]["f"] + days[ds]["t"] + days[ds]["dl"]
        rows = [{"d": ds[5:].replace("-", "/"), **{k: round(x, 1) for k, x in days[ds].items()}} for ds in keys]
        if rows:
            out["inst_chart"] = _build_tw_flow_chart(rows)
            out["inst_sum"] = {"n": len(rows), **{k: round(sum(days[ds][k] for ds in keys), 1) for k in ("f", "t", "dl", "tot")}}
    except Exception as e:
        logger.warning(f"FinMind 三大法人歷史 failed: {e}")
    return out


def fetch_geopolitics() -> dict:
    """讀取 geopolitics.json（由 Claude WebSearch 生成）"""
    try:
        if os.path.exists(GEOPOLITICS_FILE):
            with open(GEOPOLITICS_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception as e:
        logger.warning(f"Geopolitics file failed: {e}")
    return None


# ── 國際局勢 v19：四大議題卡（台海／兩岸、美中貿易、中東／以阿戰爭、俄烏戰爭）──────────────────
# geopolitics.json 的 issues[]（Claude 排程每班寫入）＋ 這裡補上可自動算的欄位：
#   level 1–5 → 情勢燈號；trend up/flat/down → 箭頭
#   kpis[].since "YYYY-MM-DD" → 「第 N 天」；kpis[].until → 「倒數 N 天」；kpis[].market "布蘭特原油" → 即時價格
#   kpis[].track "pla_aircraft" → 每班數值寫進 geo_history.json，畫近 14 筆長條圖（共機架次等）
GEO_HISTORY_FILE = os.path.join(os.path.dirname(__file__), "geo_history.json")
GEO_LEVELS = {1: ("緩和", "#22c55e"), 2: ("穩定", "#84cc16"), 3: ("緊張", "#eab308"),
              4: ("升溫", "#f97316"), 5: ("危機", "#ef4444")}
GEO_TRENDS = {"up": ("▲ 升溫", "#f97316"), "flat": ("► 持平", "#94a3b8"), "down": ("▼ 降溫", "#22c55e")}


def _resolve_geo(geo: dict, markets: list) -> dict:
    if not geo or not geo.get("issues"):
        return geo
    today = datetime.now(TAIPEI_TZ).date()
    mk = {m["name"]: m for m in markets if m.get("name")}
    try:
        hist = json.load(open(GEO_HISTORY_FILE, encoding="utf-8")) if os.path.exists(GEO_HISTORY_FILE) else {}
    except Exception:
        hist = {}
    dirty = False
    for iss in geo["issues"]:
        lv = int(iss.get("level") or 2)
        iss["level_lbl"], iss["level_color"] = GEO_LEVELS.get(lv, GEO_LEVELS[2])
        iss["trend_lbl"], iss["trend_color"] = GEO_TRENDS.get(iss.get("trend", "flat"), GEO_TRENDS["flat"])
        for k in iss.get("kpis", []):
            try:
                if k.get("since"):
                    k["value"] = (today - date.fromisoformat(k["since"])).days + 1
                    k.setdefault("pre", "第")
                    k.setdefault("unit", "天")
                elif k.get("until"):
                    k["value"] = max((date.fromisoformat(k["until"]) - today).days, 0)
                    k.setdefault("pre", "倒數")
                    k.setdefault("unit", "天")
                elif k.get("market") in mk:
                    m = mk[k["market"]]
                    k["value"] = (m.get("symbol") or "") + (m.get("price_fmt") or "N/A")
                    k.setdefault("unit", m.get("unit", ""))
                    k["chg"] = m.get("change_pct")
            except Exception as e:
                logger.warning(f"geo kpi {k.get('label')} failed: {e}")
            if k.get("track") and isinstance(k.get("value"), (int, float)):
                d = k.get("date") or today.isoformat()
                if hist.setdefault(k["track"], {}).get(d) != k["value"]:
                    hist[k["track"]][d] = k["value"]
                    dirty = True
                pts = sorted(hist[k["track"]].items())[-14:]
                top = max([v for _, v in pts] + [1])
                k["hist"] = [{"d": f"{int(ds[5:7])}/{int(ds[8:10])}", "v": v,
                              "h": round(v / top * 100, 1)} for ds, v in pts]
    if dirty:
        try:
            with open(GEO_HISTORY_FILE, "w", encoding="utf-8") as f:
                json.dump(hist, f, ensure_ascii=False, indent=1, sort_keys=True)
        except Exception as e:
            logger.warning(f"geo_history write failed: {e}")
    return geo


FF_MONTH_CODES = "FGHJKMNQUVXZ"          # 期貨月份代碼 1~12 月


def _ff_implied_rate(year: int, month: int):
    """30 天期 Fed Funds 期貨（CBOT ZQ）該月合約的隱含平均利率＝100 − 期貨價"""
    sym = f"ZQ{FF_MONTH_CODES[month - 1]}{year % 100:02d}.CBT"
    p = _get_quote(sym).get("price")
    return (100.0 - p) if p else None


def _get_effr():
    """紐約聯儲公布的最新有效聯邦資金利率（EFFR），回傳 (利率, 日期)"""
    try:
        r = requests.get("https://markets.newyorkfed.org/api/rates/unsecured/effr/last/1.json",
                         headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
        x = r.json()["refRates"][0]
        return float(x["percentRate"]), x.get("effectiveDate")
    except Exception as e:
        logger.warning(f"EFFR fetch failed: {e}")
        return None, None


def fetch_fed_hike_odds() -> dict:
    """Fed 下次 FOMC 升／降息機率——CME FedWatch 同一套方法，用 Fed Funds 期貨反推。

    會議月合約均價 = (會前天數 × 現行 EFFR + 會後天數 × 會後利率) / 當月天數
      → 會後利率 = (均價 × 當月天數 − 現行 EFFR × 會前天數) / 會後天數
    會議落在月底（會後不足 7 天）時單月資訊太少，改用下個月合約均價當會後利率（FedWatch 同法）。
    會後利率 − 現行 EFFR 的差距以 25bp 為一碼，拆成相鄰兩個碼數的機率。

    為何不沿用手動釘住：2026/06 手寫「維持（CME FedWatch 約 70%）」到 9 月仍掛在卡片上，
    當時期貨已隱含逾九成升息——市場預期每天在變，只能即時算。
    """
    import calendar, math
    from zoneinfo import ZoneInfo
    ny  = datetime.now(ZoneInfo("America/New_York"))
    tdy = ny.date()
    # 決議於美東 14:00 公布；當天 14:30 後視為已開完、改看下一場
    upcoming = [d for d in FOMC_DATES_2026
                if d > tdy or (d == tdy and ny.hour * 60 + ny.minute < 14 * 60 + 30)]
    if not upcoming:
        return {}
    mtg = upcoming[0]
    effr, effr_date = _get_effr()
    if effr is None:
        return {}
    days = calendar.monthrange(mtg.year, mtg.month)[1]
    pre, post_days = mtg.day, days - mtg.day          # 決議隔日生效：會議當天仍計舊利率
    if post_days >= 7:
        avg = _ff_implied_rate(mtg.year, mtg.month)
        if avg is None:
            return {}
        post   = (avg * days - effr * pre) / post_days
        method = f"{mtg.month} 月合約"
    else:
        ny_, nm_ = (mtg.year + 1, 1) if mtg.month == 12 else (mtg.year, mtg.month + 1)
        post = _ff_implied_rate(ny_, nm_)
        if post is None:
            return {}
        method = f"{nm_} 月合約"

    delta = (post - effr) * 100                       # bp
    probs, text = _odds_from_delta(delta)
    return {
        "meeting":  f"{mtg.month}/{mtg.day}",
        "effr":     round(effr, 2), "effr_date": effr_date,
        "base":     round(effr, 2), "base_lbl": "EFFR", "src": "Fed Funds 期貨",
        "implied":  round(post, 3), "delta_bp": round(delta, 1),
        "method":   method,
        "probs":    probs,
        "text":     f"{text}（Fed Funds 期貨隱含，{mtg.month}/{mtg.day} 會議）",
    }


def _odds_from_delta(delta_bp: float):
    """會後隱含利率與現行利率的差距（bp）→ 以 25bp 為一碼拆成相鄰兩個碼數的機率（FedWatch 同法）。
    回傳 ({標籤: 機率}, 「維持 90%／升息 1 碼 10%」)，依機率高→低排序。"""
    import math
    steps = delta_bp / 25.0
    if abs(steps) < 0.02:
        probs = {0: 1.0}
    else:
        lo_step = math.floor(steps)
        p_hi    = steps - lo_step
        probs   = {lo_step: 1 - p_hi, lo_step + 1: p_hi}

    def _lbl(k):
        return "維持" if k == 0 else (f"升息 {k} 碼" if k > 0 else f"降息 {-k} 碼")

    ranked = sorted(((k, p) for k, p in probs.items() if p >= 0.005), key=lambda kv: -kv[1])
    return ({_lbl(k): round(p, 3) for k, p in ranked},
            "／".join(f"{_lbl(k)} {p * 100:.0f}%" for k, p in ranked))


# ── ECB／BOJ 下次會議機率（v19）：3 個月期隔夜利率期貨反推，FedWatch 同一套邏輯 ──────────────
# 3 個月期期貨的結算＝參考期間（IMM：合約月第三個週三 → 三個月後第三個週三，不含末日）隔夜利率平均，
# 期貨價 = 100 − 平均利率。期間內：已實現天數用官方每日利率、會議生效前用最新一筆、生效後為未知的會後利率：
#   會後利率 = (平均 × 總天數 − 已實現加總 − 最新利率 × 生效前剩餘天數) / 生效後天數
# 為何不用選擇權：央行機率的業界標準（CME FedWatch、Bloomberg WIRP）本來就是用期貨／OIS 反推；
# 歐元、日圓短率選擇權成交極少且無免費報價，算出來雜訊比期貨大。
# 資料源（皆免費、免金鑰）：
#   ECB：CME 3 個月 €STR 期貨（Yahoo ESR{月碼}{年}.CME，成交稀薄，僅有成交日才有價）＋ ECB Data Portal 每日 €STR
#   BOJ：大阪交易所 3 個月 TONA 期貨每日結算價（JPX 結算價 CSV，無成交也有結算價）＋ 日銀時系列 API 每日無擔保隔夜拆款利率
def _third_wed(y: int, m: int) -> date:
    d = date(y, m, 1)
    return d + timedelta(days=(2 - d.weekday()) % 7 + 14)


def _imm_period(d: date):
    """d 所在的 3 個月 IMM 參考期間 (起, 迄, 合約月 YYYYMM)：起＝季月第三個週三（含）、迄＝下個季月第三個週三（不含）"""
    y, m = d.year, d.month - (d.month - 1) % 3 + 2        # 本季季月（3/6/9/12）
    start = _third_wed(y, m)
    if d < start:
        y, m = (y - 1, 12) if m == 3 else (y, m - 3)
        start = _third_wed(y, m)
    ny, nm = (y + 1, 3) if m == 12 else (y, m + 3)
    return start, _third_wed(ny, nm), y * 100 + m


def _ffill_daily(obs: dict, start: date, end: date) -> dict:
    """官方每日利率（僅營業日）→ 逐日曆日序列：週末／假日沿用前一營業日（期貨結算即依此計息）"""
    out, last = {}, None
    prior = [k for k in obs if k < start]
    if prior:
        last = obs[max(prior)]
    d = start
    while d < end:
        if d in obs:
            last = obs[d]
        if last is not None and d <= max(obs):
            out[d] = last
        d += timedelta(days=1)
    return out


def _estr_obs() -> dict:
    """ECB Data Portal：€STR 每日利率（近 130 筆）→ {date: %}"""
    r = requests.get("https://data-api.ecb.europa.eu/service/data/EST/B.EU000A2X2A25.WT"
                     "?lastNObservations=130&format=csvdata", timeout=20)
    import csv, io
    return {datetime.strptime(x["TIME_PERIOD"], "%Y-%m-%d").date(): float(x["OBS_VALUE"])
            for x in csv.DictReader(io.StringIO(r.text)) if x.get("OBS_VALUE")}


def _tona_obs() -> dict:
    """日銀時系列統計 API：無擔保隔夜拆款利率（TONA）每日平均 → {date: %}"""
    start = (datetime.now(TAIPEI_TZ).date() - timedelta(days=130)).strftime("%Y%m")
    r = requests.get("https://www.stat-search.boj.or.jp/api/v1/getDataCode"
                     f"?format=json&lang=en&db=FM01&code=STRDCLUCON&startDate={start}", timeout=20)
    v = r.json()["RESULTSET"][0]["VALUES"]
    return {datetime.strptime(str(d), "%Y%m%d").date(): float(x)
            for d, x in zip(v["SURVEY_DATES"], v["VALUES"]) if x is not None}


def _esr_price(contract: int):
    """CME 3 個月 €STR 期貨（Yahoo）→ (價格, 成交日)；超過 10 天沒成交視為無效"""
    sym = f"ESR{FF_MONTH_CODES[contract % 100 - 1]}{contract // 100 % 100:02d}.CME"
    q = _get_quote(sym)
    p, ts = q.get("price"), q.get("market_time")
    if not p:
        return None, None
    d = datetime.fromtimestamp(ts, TAIPEI_TZ).date() if ts else None
    if d and (datetime.now(TAIPEI_TZ).date() - d).days > 10:
        logger.warning(f"{sym} 最後成交 {d} 已逾 10 天，不採用")
        return None, None
    return p, d


def _jpx_tona_price(contract: int):
    """大阪交易所 3 個月 TONA 期貨最新結算價（JPX 每日結算價 CSV，約 4MB）→ (價格, 結算日)"""
    base = "https://www.jpx.co.jp"
    html = requests.get(f"{base}/english/markets/derivatives/settlement-price/index.html",
                        headers={"User-Agent": "Mozilla/5.0"}, timeout=20).text
    m = re.search(r'href="([^"]*rb_e(\d{8})\.csv)"', html)
    if not m:
        return None, None
    txt = requests.get(base + m.group(1), headers={"User-Agent": "Mozilla/5.0"},
                       timeout=60).content.decode("latin-1", errors="replace")
    for line in txt.splitlines():
        c = line.split(",")
        if len(c) > 5 and c[1].startswith("FUT_TOA3M_") and c[3] == str(contract) and c[5]:
            return float(c[5]), datetime.strptime(m.group(2), "%Y%m%d").date()
    return None, None


# 每家：(會議日程, 生效日規則, 期貨價函式, 每日利率函式, 現行利率簡稱, 期貨名稱)
#   ECB：週四決議 → 下週三生效（2024/09 起新操作框架；9/10 決議 9/16 生效）
#   BOJ：決議後下一個營業日生效（9/18 週五決議，日本連假後 9/24 生效；此處只跳週末，假日誤差 1–2 天可忽略）
_STIR_CFG = {
    "歐洲央行 (ECB)": (ECB_DATES_2026, lambda d: d + timedelta(days=(2 - d.weekday()) % 7 or 7),
                       _esr_price, _estr_obs, "€STR", "CME €STR 期貨"),
    "日本央行 (BOJ)": (BOJ_DATES_2026, lambda d: d + timedelta(days=3 if d.weekday() == 4 else 1),
                       _jpx_tona_price, _tona_obs, "TONA", "大阪交易所 TONA 期貨"),
}


def fetch_stir_odds(name: str) -> dict:
    """ECB／BOJ 下次會議升／降息機率（3 個月期隔夜利率期貨反推）；失敗回 {}，卡片改顯示釘住文字"""
    from zoneinfo import ZoneInfo
    dates, eff_fn, px_fn, obs_fn, base_lbl, src = _STIR_CFG[name]
    now = datetime.now(ZoneInfo("Asia/Taipei"))
    upcoming = [d for d in dates if _release_tpe(name, d)[0] > now]
    if not upcoming:
        return {}
    mtg = upcoming[0]
    eff = eff_fn(mtg)
    start, end, contract = _imm_period(eff)
    n_after = (end - eff).days
    if n_after < 10:                         # 會議太靠近期間尾端，單一合約資訊不足
        return {}
    price, px_date = px_fn(contract)
    if not price:
        return {}
    obs = obs_fn()
    if not obs:
        return {}
    prev = [d for d in dates if d < mtg]
    if prev and eff_fn(prev[-1]) > max(obs):    # 上次決議已公布但尚未生效：最新利率不是會前利率，先不算
        return {}
    realized = _ffill_daily(obs, start, end)
    base = obs[max(obs)]                     # 最新官方利率＝會前利率
    total = (end - start).days
    n_mid = sum(1 for i in range((eff - start).days)
                if start + timedelta(days=i) not in realized)
    known = sum(v for d, v in realized.items() if d < eff)
    avg   = 100.0 - price
    post  = (avg * total - known - base * n_mid) / n_after
    later = [d for d in dates if mtg < d and eff_fn(d) < end]
    probs, text = _odds_from_delta((post - base) * 100)
    cm = contract % 100
    return {
        "meeting":  f"{mtg.month}/{mtg.day}",
        "base":     round(base, 3), "base_lbl": base_lbl, "src": src,
        "implied":  round(post, 3), "delta_bp": round((post - base) * 100, 1),
        "method":   f"{cm} 月合約 {price:g}｜{px_date.month}/{px_date.day}"
                    + ("；假設下一場前不再調整" if later else ""),
        "probs":    probs,
        "text":     f"{text}（{src}隱含，{mtg.month}/{mtg.day} 會議）",
    }


# 有固定會議日程的央行（PBOC 為每月 LPR，無會議日程，不列入）
_CB_MEETING_DATES = {
    "聯準會 (Fed)":   FOMC_DATES_2026,
    "歐洲央行 (ECB)": ECB_DATES_2026,
    "中央銀行 (CBC)": CBC_DATES_2026,
    "日本央行 (BOJ)": BOJ_DATES_2026,
    "韓國央行 (BOK)": BOK_DATES_2026,
}


def _fomc_statement(d: date) -> dict:
    """聯準會官網當場會議聲明（monetary{YYYYMMDD}a.htm）→ {action, bps, votes}；抓不到回 {}"""
    import html as _html
    from fractions import Fraction
    url = f"https://www.federalreserve.gov/newsevents/pressreleases/monetary{d:%Y%m%d}a.htm"
    r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
    if r.status_code != 200:
        return {}
    r.encoding = "utf-8"                      # 伺服器未標 charset，requests 會誤判成 latin-1 把破折號解成亂碼
    t = _html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", r.text)))
    m = re.search(r"decided to (maintain|raise|lower) the target range for the federal funds rate "
                  r"(?:by ([\d/ -]+?) percentage point )?(?:at|to) ([\d/ -]+?) to ([\d/ -]+?) percent", t)
    if not m:
        return {}
    out = {"action": {"maintain": "維持", "raise": "升息", "lower": "降息"}[m.group(1)], "bps": 0}
    if m.group(2):                            # 「by 1/4 percentage point」→ 25bp
        out["bps"] = int(sum(Fraction(x) for x in m.group(2).replace("-", " ").split()) * 100)
    elif out["action"] != "維持":
        out["bps"] = 25
    v = re.search(r"by a (\d+)\s*[–-]\s*(\d+) vote", t)
    out["votes"] = f"{v.group(1)}-{v.group(2)}" if v else ("全票" if "unanimous" in t else "")
    return out


def _ecb_dfr_changes() -> dict:
    """ECB Data Portal 存款利率（DFR）變動點 → {生效日: %}；序列只在利率變動時新增一筆"""
    r = requests.get("https://data-api.ecb.europa.eu/service/data/FM/B.U2.EUR.4F.KR.DFR.LEV"
                     "?lastNObservations=12&format=csvdata", timeout=20)
    import csv, io
    return {datetime.strptime(x["TIME_PERIOD"], "%Y-%m-%d").date(): float(x["OBS_VALUE"])
            for x in csv.DictReader(io.StringIO(r.text)) if x.get("OBS_VALUE")}


def _decision_from_levels(before: float, after: float) -> tuple:
    """會前／會後政策利率 → (升息／降息／維持, bp)；隔夜利率有 1–2bp 雜訊，取整到 5bp、<10bp 視為維持"""
    bp = int(round((after - before) * 100 / 5) * 5)
    if abs(bp) < 10:
        return "維持", 0
    return ("升息" if bp > 0 else "降息"), abs(bp)


def _auto_last_decision(result: dict) -> None:
    """「上次決議」自動判斷，取代 CB_DECISION_META 手動釘住（失敗時保留釘住值，再交給 _stale_guard）
      Fed：聯準會官網會議聲明（公布當下即可抓，含票數）
      ECB：ECB 官方 DFR 變動序列；決議後 2 天內查無新變動點才判「維持」（避免官網尚未登錄就誤判）
      BOJ：TONA 隔夜利率生效日前後比對（日銀 API 約晚 2 個營業日，期間維持釘住／待更新）
      CBC／BOK／PBOC 無穩定來源，仍手動維護"""
    from zoneinfo import ZoneInfo
    now = datetime.now(ZoneInfo("Asia/Taipei"))

    def _last_mtg(name):
        past = [d for d in _CB_MEETING_DATES[name] if _release_tpe(name, d)[0] <= now]
        return max(past) if past else None

    def _apply(name, mtg, action, bps, votes=""):
        r = result.get(name)
        if r is None:
            return
        r.update(last_action=action, last_bps=bps, last_date=f"{mtg.month}/{mtg.day}",
                 last_votes=votes, last_auto=True)
        logger.info(f"{name} 上次決議自動判斷：{mtg:%m/%d} {action} {bps}bp {votes}")

    # ── Fed ──
    mtg = _last_mtg("聯準會 (Fed)")
    if mtg:
        try:
            s = _fomc_statement(mtg)
            if s:
                _apply("聯準會 (Fed)", mtg, s["action"], s["bps"], s["votes"])
        except Exception as e:
            logger.warning(f"Fed 會議聲明抓取失敗：{e}")

    # ── ECB ──
    mtg = _last_mtg("歐洲央行 (ECB)")
    if mtg:
        try:
            ch = _ecb_dfr_changes()
            prior = [d for d in ch if d <= mtg]
            new = [d for d in ch if d > mtg]
            if prior and new:
                a, b = _decision_from_levels(ch[max(prior)], ch[min(new)])
                _apply("歐洲央行 (ECB)", mtg, a, b)
            elif prior and now - _release_tpe("歐洲央行 (ECB)", mtg)[0] >= timedelta(days=2):
                _apply("歐洲央行 (ECB)", mtg, "維持", 0)
        except Exception as e:
            logger.warning(f"ECB DFR 變動序列抓取失敗：{e}")

    # ── BOJ ──
    mtg = _last_mtg("日本央行 (BOJ)")
    if mtg:
        try:
            obs = _tona_obs()
            eff = _STIR_CFG["日本央行 (BOJ)"][1](mtg)
            pre = [obs[d] for d in sorted(obs) if d <= mtg][-3:]
            post = [obs[d] for d in sorted(obs) if d >= eff][:3]
            if pre and post:
                a, b = _decision_from_levels(sum(pre) / len(pre), sum(post) / len(post))
                _apply("日本央行 (BOJ)", mtg, a, b)
        except Exception as e:
            logger.warning(f"BOJ TONA 判斷失敗：{e}")


def _stale_guard(result: dict) -> None:
    """CB_DECISION_META 是手動釘住的；若某央行已開過新會議、釘住值還停在更早日期，
    改標「待更新」而不是繼續顯示舊結論（2026/09 發現 Fed/BOK/BOJ 皆停在舊會議）。
    以「台北公布時刻已過」才算開完（_release_tpe，涵蓋 Fed 美東 14:00 ＝ 台北隔日凌晨等時差）。"""
    from zoneinfo import ZoneInfo
    now = datetime.now(ZoneInfo("Asia/Taipei"))
    for name, dates in _CB_MEETING_DATES.items():
        r = result.get(name)
        past = [d for d in dates if _release_tpe(name, d)[0] <= now]
        if not r or not past:
            continue
        last_mtg = max(past)
        try:
            m, dd = (int(x) for x in str(r.get("last_date", "")).split("/"))
            meta_d = date(last_mtg.year, m, dd)
            if meta_d > now.date():                 # 跨年：釘住的是去年底的會議
                meta_d = date(last_mtg.year - 1, m, dd)
        except Exception:
            continue
        if meta_d < last_mtg:
            logger.warning(f"{name} CB_DECISION_META 停在 {r.get('last_date')}，"
                           f"但 {last_mtg:%m/%d} 已開會 → 標示待更新")
            r["last_action"], r["last_bps"] = "待更新", 0
            r["last_date"] = f"{last_mtg.month}/{last_mtg.day}"
            if "odds" not in r:                     # Fed／ECB／BOJ 的預期由期貨自動算，不受影響
                r["forecast"] = f"—（{last_mtg.month}/{last_mtg.day} 會議結果待更新）"


# 各央行決議公布時間（當地時區、時、分、是否約略、旗幟、簡稱）→ 換算台北時間、倒數、行事曆用
# Fed 美東 14:00、ECB 法蘭克福 14:15、LPR 北京 09:00 為官方固定時間；
# BOJ 無固定公布時間（約當地中午）、BOK 約 10:00、CBC 約 16:00，顯示時標「約」。
_CB_RELEASE = {
    "聯準會 (Fed)":    ("America/New_York", 14,  0, False, "🇺🇸", "Fed"),
    "中國央行 (PBOC)": ("Asia/Shanghai",     9,  0, False, "🇨🇳", "LPR"),
    "歐洲央行 (ECB)":  ("Europe/Berlin",    14, 15, False, "🇪🇺", "ECB"),
    "中央銀行 (CBC)":  ("Asia/Taipei",      16,  0, True,  "🇹🇼", "央行"),
    "日本央行 (BOJ)":  ("Asia/Tokyo",       12,  0, True,  "🇯🇵", "BOJ"),
    "韓國央行 (BOK)":  ("Asia/Seoul",       10,  0, True,  "🇰🇷", "BOK"),
}
_WEEKDAY_ZH = "一二三四五六日"


def _release_tpe(name: str, d: date):
    """某央行在 d（當地會議日）的決議公布時刻換算成台北時間 → (aware datetime, 顯示字串)"""
    from zoneinfo import ZoneInfo
    tz, hh, mm, approx, _, _ = _CB_RELEASE[name]
    tpe = datetime(d.year, d.month, d.day, hh, mm, tzinfo=ZoneInfo(tz)).astimezone(ZoneInfo("Asia/Taipei"))
    return tpe, f"{'約 ' if approx else ''}{tpe.month}/{tpe.day} {tpe:%H:%M}"


def _cb_schedule(name: str, start: date) -> list:
    """該央行會議日清單（手動日程 _DATES_2026；PBOC＝自 start 所在月起 14 個月的 LPR 日）"""
    if name == "中國央行 (PBOC)":
        out, y, m = [], start.year, start.month
        for _ in range(14):
            out.append(_lpr_date(y, m))
            y, m = (y + 1, 1) if m == 12 else (y, m + 1)
        return out
    return list(_CB_MEETING_DATES.get(name, []))


def _attach_next_meeting(result: dict) -> None:
    """每家央行補上下次會議日、台北公布時間與倒數天數。
    以「台北公布時刻」判斷：公布後立刻跳到下一場（例：CBC 當天 16:00 後即改顯示下一次）。"""
    from zoneinfo import ZoneInfo
    now = datetime.now(ZoneInfo("Asia/Taipei"))
    for name, r in result.items():
        if name not in _CB_RELEASE:
            continue
        for d in _cb_schedule(name, now.date() - timedelta(days=31)):
            tpe, lbl = _release_tpe(name, d)
            if tpe > now:
                r.update({
                    "next_date":   d.isoformat(),
                    "next_md":     f"{d.month}/{d.day}（{_WEEKDAY_ZH[d.weekday()]}）",
                    "release_tpe": lbl,
                    "release_iso": tpe.isoformat(),
                    "days_to":     (tpe.date() - now.date()).days,
                })
                break


def _attach_stance(result: dict) -> None:
    """為每張央行卡片標出「市場預期」的鷹鴿立場（v17）。

    Fed 有期貨機率 → 取機率最高者（升息＝鷹派、降息＝鴿派、維持＝中性）；
    其餘依 forecast 文字關鍵字判斷，兩邊都出現或都沒有 → 中性。
    顏色沿用台股慣例：鷹派（緊縮）紅、鴿派（寬鬆）綠、中性灰。
    """
    STY = {"鷹派": ("#ef4444", "rgba(239,68,68,0.18)"),
           "鴿派": ("#22c55e", "rgba(34,197,94,0.18)"),
           "中性": ("#94a3b8", "rgba(148,163,184,0.16)")}
    for r in result.values():
        lab = None
        probs = (r.get("odds") or {}).get("probs") or {}
        if probs:
            top = max(probs.items(), key=lambda kv: kv[1])[0]
            lab = "鷹派" if "升息" in top else "鴿派" if "降息" in top else "中性"
        if lab is None:
            txt  = str(r.get("forecast", ""))
            hawk = any(k in txt for k in ("升息", "偏鷹", "鷹派", "緊縮"))
            dove = any(k in txt for k in ("降息", "偏鴿", "鴿派", "寬鬆"))
            lab  = "鷹派" if hawk and not dove else "鴿派" if dove and not hawk else "中性"
        col, bg = STY[lab]
        r["stance"] = {"label": lab, "color": col, "bg": bg}


def build_cb_calendar(cal_events=None) -> dict:
    """當月央行行事曆（週日起算的月曆格）＋ 接下來 6 場央行決議倒數。

    會議日來源＝各 _DATES_2026 手動日程（年度公布後一次寫死，每年底補隔年）＋ 每月 LPR 規則日；
    另把「本週高重要性經濟數據」（fetch_economic_calendar）標成 📊，滑鼠移上看明細。
    """
    import calendar as _cal
    from zoneinfo import ZoneInfo
    now   = datetime.now(ZoneInfo("Asia/Taipei"))
    today = now.date()
    y, m  = today.year, today.month

    cb_ev, data_ev = {}, {}
    for name, (_, _, _, _, flag, abbr) in _CB_RELEASE.items():
        for d in _cb_schedule(name, today - timedelta(days=62)):
            tpe, lbl = _release_tpe(name, d)
            what = "LPR 公布" if abbr == "LPR" else "利率決議"
            cb_ev.setdefault(d, []).append({
                "flag": flag, "abbr": abbr, "name": name, "release": lbl,
                "done": tpe <= now, "iso": tpe.isoformat(),
                "tip": f"{flag} {name} {what}（台北 {lbl}）",
            })
    for e in cal_events or []:
        mo = re.match(r"\s*(\d{1,2})/(\d{1,2})", str(e.get("date", "")))
        if not mo:
            continue
        try:
            d = date(y, int(mo.group(1)), int(mo.group(2)))
        except ValueError:
            continue
        data_ev.setdefault(d, []).append({
            "flag": "📊", "abbr": str(e.get("country", "")) or "數據",
            "title": f"{e.get('country', '')} {e.get('title', '')}".strip(),
            "when": str(e.get("date", "")), "kind": "data", "done": bool(e.get("actual")),
            "extra": f"預期 {e.get('forecast', '—')}／前值 {e.get('previous', '—')}"
                     + (f"／實際 {e.get('actual')}" if e.get("actual") else ""),
        })

    weeks = []
    for wk in _cal.Calendar(firstweekday=6).monthdatescalendar(y, m):
        row = []
        for d in wk:
            inm  = d.month == m
            cbs  = cb_ev.get(d, []) if inm else []
            dats = data_ev.get(d, []) if inm else []
            evs  = [{"flag": c["flag"], "abbr": c["abbr"],
                     "title": f"{c['name']} {'LPR 公布' if c['abbr'] == 'LPR' else '利率決議'}",
                     "when": f"台北 {c['release']}", "kind": "cb", "done": c["done"],
                     "extra": ""} for c in cbs] + dats
            row.append({
                "day": d.day, "in_month": inm, "is_today": d == today, "past": d < today,
                "date_md": f"{d.month}/{d.day}（{_WEEKDAY_ZH[d.weekday()]}）",
                "flags": "".join(c["flag"] for c in cbs),
                "abbrs": [c["abbr"] for c in cbs],
                "has_cb": bool(cbs), "n_data": len(dats), "events": evs,
                "tip": "\n".join([c["tip"] for c in cbs] + [f"📊 {x['when']} {x['title']}" for x in dats]),
            })
        weeks.append(row)

    nxt = sorted((c for cs in cb_ev.values() for c in cs if not c["done"]), key=lambda c: c["iso"])[:6]
    upcoming = []
    for c in nxt:
        rd = datetime.fromisoformat(c["iso"]).date()
        upcoming.append({"flag": c["flag"], "abbr": c["abbr"], "release": c["release"],
                         "iso": c["iso"], "days": (rd - today).days})
    return {"title": f"{y} 年 {m} 月", "weeks": weeks, "upcoming": upcoming}


def fetch_cb_rates() -> dict:
    """央行利率：四家每日自動抓，每家三層 fallback（主來源 → 備援爬蟲 → 上次 cache → hardcoded）"""
    result = {}

    def _resolve(name: str, primary_fn, secondary_fn, hardcoded: str) -> str:
        """三層 fallback：primary → secondary → 上次 cache → hardcoded"""
        # Tier 1: 主來源（FRED 或官網）
        try:
            v = primary_fn()
            if v:
                logger.info(f"{name} rate from primary: {v}")
                return v
        except Exception as e:
            logger.warning(f"{name} primary failed: {e}")
        # Tier 2: 備援來源
        if secondary_fn:
            try:
                v = secondary_fn()
                if v:
                    logger.info(f"{name} rate from secondary: {v}")
                    return v
            except Exception as e:
                logger.warning(f"{name} secondary failed: {e}")
        # Tier 3: 上次 cache（last-known-good）
        cached, cached_ts = _read_last_cb_rate(name)
        if cached:
            logger.warning(f"{name} using last-known-good from cache ({cached_ts}): {cached}")
            return cached
        # Tier 4: hardcoded final fallback
        logger.warning(f"{name} all sources failed, using hardcoded: {hardcoded}")
        return hardcoded

    # ── Fed ──
    def _fed_fred():
        l = _get_fred_csv("DFEDTARL", 3)
        u = _get_fred_csv("DFEDTARU", 3)
        return f"{l[-1][1]:.2f}–{u[-1][1]:.2f}" if (l and u) else ""

    fed_rate = _resolve("聯準會 (Fed)", _fed_fred, _scrape_fed_official, "3.75–4.00")

    # ── ECB ──
    # ECB 決議後約一週才生效（2026/09/10 決議 → 09/16 生效），FRED ECBDFR 是「每日生效利率」，
    # 生效日之前、以及 FRED 尚未補上生效日當天時，都還是舊值（09/16 實測 FRED 仍 2.25）。
    # → 與手動釘住的「最近一次決議新利率＋生效日」比日期，較新者勝。每次 ECB 會後更新 ECB_PINNED。
    ECB_PINNED = ("2.50", date(2026, 9, 16))

    def _ecb_fred():
        r = _get_fred_csv("ECBDFR", 3)
        if not r:
            return ""
        pin_rate, pin_eff = ECB_PINNED
        last_obs = datetime.strptime(r[-1][0], "%Y-%m-%d").date()
        if pin_eff <= datetime.now(TAIPEI_TZ).date() and last_obs < pin_eff:
            return pin_rate
        return f"{r[-1][1]:.2f}"

    ecb_rate = _resolve("歐洲央行 (ECB)", _ecb_fred, _scrape_ecb_official, "2.50")

    # ── BOJ（釘住政策利率，手動維護）──
    # 不靠 FRED IRSTJPN156N：該序列為舊貼現率定義、嚴重落後，會與真實政策利率日日打架。
    # BOJ 一年僅 8 次會，利率為已知離散值；每次會後（見 BOJ_DATES_2026）手動更新此值。
    # 2026/06/16 升息一碼至 1.00%（7-1 票）；2026/09/18 再升一碼至 1.25%（7-2 票，31 年新高，9/24 生效）。
    # 2026/12/18 再升一碼至 1.50%（7-2 票，12/21 生效）。
    boj_rate = "1.50"

    # ── BoE（英國央行 Bank Rate）──
    # 2026/07/25 起不再顯示英國央行卡片；_scrape_boe_* 與 BOE_DATES_2026 保留供未來復用。

    # ── PBOC（中國央行 7 天逆回購，釘住手動維護）──
    # 不靠 tradingeconomics：TE「China interest rate」＝1 年期 LPR（3.00%），
    # 並非本卡要顯示的 7 天逆回購政策利率（對標 Fed Funds / ECB DFR）。
    # 7 天逆回購為離散政策利率、變動於已知日程；每次 PBOC 調整後手動更新此值。
    # 2025/05 降至 1.40%（CB_DECISION_META 手動追蹤 PBOC 決議與 LPR 預期）。
    pboc_rate = "1.40"

    # ── BOK（韓國央行基準利率 Base Rate，釘住手動維護）──
    # 同 BOJ/PBOC 做法：一年僅 8 次會、利率為已知離散值，釘住比抓不穩 API 可靠。
    # 2026/07/16 升息一碼至 2.75%（2023/01 以來首度升息）；2026/08/27 再升一碼至 3.00%
    # （6-1 票，連兩升，2025/01 以來最高）。每次會後（見 BOK_DATES_2026）手動更新此值。
    # 2026/11/26 升一碼至 3.25%（5-2 票）。
    bok_rate = "3.25"

    # ── CBC（台灣央行重貼現率）──
    def _cbc_official():
        import re as _re
        resp = requests.get(
            'https://www.cbc.gov.tw/tw/cp-534-4088-F0CAF-2.html',
            headers={'User-Agent': 'Mozilla/5.0'}, timeout=15)
        # 必須錨定 <h3>重貼現率</h3> 後緊接的數字：頁面前段「最新消息」也會出現「重貼現率」，
        # 2026/12 曾因此誤抓到 M2 年增率 6.10%。保留官網原始小數位（半碼＝2.125，不可取兩位）。
        m = _re.search(r'<h3>重貼現率</h3>\s*<span class="date">[^<]*</span>\s*'
                       r'<span class="info"><em>([\d.]+)%</em>', resp.text)
        return m.group(1) if m and 0 < float(m.group(1)) <= 5 else ""

    cbc_rate = _resolve("中央銀行 (CBC)", _cbc_official, None, "2.125")

    # 顯示順序（3 欄 × 2 列）：上列 美國 → 中國 → 歐洲；下列 台灣 → 日本 → 韓國
    result["聯準會 (Fed)"]    = {"rate": fed_rate,  "next": _next_meeting(FOMC_DATES_2026)}
    result["中國央行 (PBOC)"] = {"rate": pboc_rate, "next": _next_pboc_lpr_date() + "（LPR）"}
    result["歐洲央行 (ECB)"]  = {"rate": ecb_rate,  "next": _next_meeting(ECB_DATES_2026)}
    result["中央銀行 (CBC)"]  = {"rate": cbc_rate,  "next": _next_meeting(CBC_DATES_2026)}
    result["日本央行 (BOJ)"]  = {"rate": boj_rate,  "next": _next_meeting(BOJ_DATES_2026)}
    result["韓國央行 (BOK)"]  = {"rate": bok_rate,  "next": _next_meeting(BOK_DATES_2026)}

    # 合併「上次決議 + 下次預期」（手動維護的離散資料）→ 每行多出 last_action/last_bps/last_date/forecast
    for _name, _meta in CB_DECISION_META.items():
        if _name in result:
            result[_name].update(_meta)

    # Fed 下次會議預期：以 Fed Funds 期貨即時計算，覆寫手動釘住的 forecast（失敗才用釘住備援）
    try:
        odds = fetch_fed_hike_odds()
    except Exception as e:
        logger.warning(f"fetch_fed_hike_odds failed: {e}")
        odds = {}
    if odds.get("text"):
        result["聯準會 (Fed)"]["forecast"] = odds["text"]
        result["聯準會 (Fed)"]["odds"] = odds

    # ECB／BOJ（v19）：3 個月期隔夜利率期貨反推，同 Fed 覆寫釘住文字
    for _name in _STIR_CFG:
        try:
            odds = fetch_stir_odds(_name)
        except Exception as e:
            logger.warning(f"fetch_stir_odds {_name} failed: {e}")
            odds = {}
        if odds.get("text"):
            result[_name]["forecast"] = odds["text"]
            result[_name]["odds"] = odds

    _auto_last_decision(result)
    _stale_guard(result)
    _attach_next_meeting(result)
    _attach_stance(result)
    return result


def fetch_spx_technical() -> dict:
    """美股技術面（針對月度投資週期）：S&P 500 + 費城半導體 (SOX)
    指標：MA20（月線）/ MA60（季線）/ MA200（年線）/ RSI(21) / 過去 1 個月走勢 / 距 52W 高
    統計學原理：觀察窗 ≈ 投資週期 時訊號雜訊比最佳；月度持倉用 21 天 RSI 比 14 天乾淨"""
    def _rsi(closes, period=21):
        deltas = [closes[i] - closes[i-1] for i in range(1, len(closes))]
        gains  = [max(d, 0)      for d in deltas[-period:]]
        losses = [abs(min(d, 0)) for d in deltas[-period:]]
        avg_g = sum(gains)  / period
        avg_l = sum(losses) / period
        if avg_l == 0:
            return 100.0
        return round(100 - 100 / (1 + avg_g / avg_l), 1)

    def _rsi_lbl(v):
        if v < 30: return '超賣'
        if v < 40: return '偏弱'
        if v < 50: return '中性偏弱'
        if v < 60: return '中性偏多'
        if v < 70: return '偏多'
        return '超買'

    def _trend_lbl(price, ma20, ma60, ma200):
        """月度視角的趨勢判讀（站上幾條均線）"""
        if price > ma20 > ma60 > ma200:
            return ('多頭排列', True)        # 完美多頭：站上月＞季＞年
        if price > ma200 and price > ma60:
            return ('多頭趨勢', True)        # 站上季線與年線
        if price < ma200 and price < ma60:
            return ('空頭趨勢', False)       # 跌破季線與年線
        return ('盤整中', None)

    def _high_lbl(pct_from_high):
        """距 52W 高的月度安全邊際判讀"""
        if pct_from_high >= -3:   return '創新高 / 強勢區'
        if pct_from_high >= -10:  return '強勢區'
        if pct_from_high >= -20:  return '修正中'
        if pct_from_high >= -30:  return '熊市邊緣'
        return '深度熊市'

    result = {}
    for key, sym, name in [('spx', '^GSPC', '標普 500 (S&P 500)'), ('sox', '^SOX', '費城半導體 (SOX)'),
                           ('twii', '^TWII', '加權指數 (TAIEX)')]:     # v19：台股區同一套技術面
        try:
            rows   = _get_ohlc(sym, '2y')   # 2y：最左那根 K 也要能往前取滿 200 日畫年線
            closes = [r['c'] for r in rows]
            if len(closes) < 200:
                result[key] = {'ok': False, 'name': name}
                continue
            price   = closes[-1]
            ma20    = sum(closes[-20:])  / 20
            ma60    = sum(closes[-60:])  / 60
            ma200   = sum(closes[-200:]) / 200
            rsi21   = _rsi(closes, 21)
            window52 = closes[-252:] if len(closes) >= 252 else closes
            high52w = max(window52)
            low52w  = min(window52)
            pct_high = (price - high52w) / high52w * 100
            # 價格軸定位圖：現價在 52W 區間的相對位置 (0~100%)
            range_pos = (price - low52w) / (high52w - low52w) * 100 if high52w > low52w else 50
            trend, trend_ok = _trend_lbl(price, ma20, ma60, ma200)

            # ── 過去 3 個月（60 交易日）日 K + 月/季/年線滾動序列（v14 共用引擎，加高＋刻度）──
            # v20：RSI(21) 改畫在 K 線下方副圖（取代卡片底部的 RSI 橫條）
            kc = _build_kchart(rows, dec=0, n_show=60, W=600, H=270, rsi=21)

            result[key] = {
                'ok':       True,
                'name':     name,
                'price':    round(price, 2),
                'ma20':     round(ma20,  2),
                'ma60':     round(ma60,  2),
                'ma200':    round(ma200, 2),
                'pct20':    round((price - ma20)  / ma20  * 100, 1),
                'pct60':    round((price - ma60)  / ma60  * 100, 1),
                'pct200':   round((price - ma200) / ma200 * 100, 1),
                'rsi':      rsi21,
                'rsi_lbl':  _rsi_lbl(rsi21),
                'high52w':  round(high52w, 2),
                'low52w':   round(low52w,  2),
                'pct_high': round(pct_high, 1),
                'high_lbl': _high_lbl(pct_high),
                'range_pos': round(range_pos, 1),  # 現價在 52W 區間的位置 0~100
                'trend':    trend,
                'trend_ok': trend_ok,
                # 過去 3 個月日 K（v14：像素座標等比縮放、含價格／日期刻度）
                'kc':        kc,
                'mtd_pct':   round(kc['chg'], 1) if kc else 0.0,
            }
        except Exception as e:
            logger.warning(f"fetch_spx_technical {sym}: {e}")
            result[key] = {'ok': False, 'name': name}
    return result


def fetch_fear_greed() -> dict:
    """Alternative.me Fear & Greed（取代 CNN，無反爬限制，Render 可用）"""
    try:
        resp = requests.get(
            "https://api.alternative.me/fng/?limit=2",
            headers={"User-Agent": "Mozilla/5.0"}, timeout=8
        )
        data = resp.json()["data"]
        score  = int(data[0]["value"])
        rating = data[0]["value_classification"]
        prev   = int(data[1]["value"])
        return {"score": score, "rating": rating, "change": score - prev}
    except Exception as e:
        logger.warning(f"Alternative.me F&G failed: {e}")

    # Fallback: VIX 推算
    try:
        vix_q = _get_quote(VIX_TICKER)
        v = vix_q.get("price")
        if v:
            if v < 12:   score, label = 85, "Extreme Greed"
            elif v < 15: score, label = 70, "Greed"
            elif v < 20: score, label = 55, "Neutral"
            elif v < 25: score, label = 38, "Fear"
            elif v < 30: score, label = 25, "Fear"
            else:        score, label = 12, "Extreme Fear"
            return {"score": score, "rating": f"{label} (VIX={v:.1f})", "change": None, "source": "vix_proxy"}
    except Exception:
        pass

    return {"score": None, "rating": "N/A", "change": None}


# ── CBOE Put/Call Ratio（從 ycharts 抓當前值，自建歷史累積）─────────────
PC_RATIO_HISTORY = os.path.join(os.path.dirname(__file__), "pc_ratio_history.json")

def fetch_put_call_ratio() -> dict:
    """CBOE Equity Put/Call Ratio：scrape ycharts 取當前值 + 自建 30 天歷史

    回傳：{
        "current": float,           # 最新值
        "change": float,            # vs 前日
        "history": [{"date","value"},...],  # 最近 30 個交易日
        "rating": str,              # 多空判讀
        "rating_color": str,        # #hex
    }
    高於 1.0 = 偏空（put 多於 call），低於 0.7 = 偏多（call 多於 put）
    """
    current = None
    # ── 主源：ycharts ──
    try:
        url = 'https://ycharts.com/indicators/cboe_equity_put_call_ratio'
        req = urllib.request.Request(url, headers={
            "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"
        })
        html = urllib.request.urlopen(req, timeout=10).read().decode(errors='replace')
        m = re.search(r'"last_value"[:\s]*"?([0-9]\.[0-9]+)', html) or \
            re.search(r'([0-9]\.[0-9]+)\s*for\s*\w+\s+\d+\s+\d{4}', html)
        if m:
            current = float(m.group(1))
    except Exception as e:
        logger.warning(f"ycharts P/C failed: {e}")

    # ── 載入歷史 ──
    history = []
    try:
        if os.path.exists(PC_RATIO_HISTORY):
            with open(PC_RATIO_HISTORY, "r") as f:
                history = json.load(f).get("history", [])
    except Exception:
        history = []

    # ── append 今日值（同日只存最新一次）──
    if current is not None:
        today = datetime.now(TAIPEI_TZ).strftime("%Y-%m-%d")
        history = [h for h in history if h.get("date") != today]
        history.append({"date": today, "value": current})
        # 只保留最近 60 天，前端只用 30 天
        history = history[-60:]
        try:
            with open(PC_RATIO_HISTORY, "w") as f:
                json.dump({"history": history}, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logger.warning(f"P/C history save failed: {e}")

    # ── 變化（vs 前一個交易日）──
    change = None
    if len(history) >= 2:
        prev = history[-2]["value"]
        if current is not None:
            change = round(current - prev, 3)

    # ── 多空判讀 ──
    if current is None:
        rating, color = "N/A", "#6b7280"
    elif current >= 1.20:
        rating, color = "極度恐慌（put 飆升）", "#ef4444"
    elif current >= 1.00:
        rating, color = "偏空", "#f97316"
    elif current >= 0.80:
        rating, color = "中性偏空", "#eab308"
    elif current >= 0.65:
        rating, color = "中性偏多", "#84cc16"
    elif current >= 0.50:
        rating, color = "偏多", "#22c55e"
    else:
        rating, color = "極度貪婪（call 主導）", "#16a34a"

    return {
        "current": current,
        "change": change,
        "history": history[-30:],   # 給前端畫 sparkline
        "rating": rating,
        "rating_color": color,
    }


# ── 日曆事件：標題中文對照表 ──────────────────────────────────────────────────
_CAL_TITLE_ZH = {
    # 就業
    "Non Farm Payrolls":                   "非農就業人數",
    "Nonfarm Payrolls":                    "非農就業人數",
    "Unemployment Rate":                   "失業率",
    "Initial Jobless Claims":              "初領失業金人數",
    "Continuing Jobless Claims":           "持續申請失業救濟",
    "ADP Nonfarm Employment Change":       "ADP 民間就業",
    "Average Hourly Earnings MoM":         "平均時薪月增",
    # 通膨（TradingView 用 Inflation Rate；FF 用 CPI）
    "Inflation Rate YoY":                  "CPI 通膨年增率",
    "Inflation Rate MoM":                  "CPI 通膨月增率",
    "Core Inflation Rate YoY":             "核心 CPI 年增率",
    "Core Inflation Rate MoM":             "核心 CPI 月增率",
    "CPI MoM":                             "CPI 月增率",
    "CPI YoY":                             "CPI 年增率",
    "Core CPI MoM":                        "核心 CPI 月增率",
    "Core CPI YoY":                        "核心 CPI 年增率",
    "PPI MoM":                             "PPI 月增率",
    "PPI YoY":                             "PPI 年增率",
    "Core PPI MoM":                        "核心 PPI 月增率",
    "Core PPI YoY":                        "核心 PPI 年增率",
    "PCE Price Index MoM":                 "PCE 物價月增率",
    "PCE Price Index YoY":                 "PCE 物價年增率",
    "Core PCE Price Index MoM":            "核心 PCE 月增率",
    "Core PCE Price Index YoY":            "核心 PCE 年增率",
    # GDP / 生產
    "GDP Growth Rate QoQ":                 "GDP 季增率",
    "GDP Growth Rate QoQ 2nd Est":         "GDP 季增率(二估)",
    "GDP Growth Rate QoQ Final":           "GDP 季增率(終值)",
    "GDP Growth Rate YoY":                 "GDP 年增率",
    "GDP Growth Rate":                     "GDP 成長率",
    # 消費 / 零售
    "Retail Sales MoM":                    "零售銷售月增率",
    "Core Retail Sales MoM":               "核心零售銷售月增率",
    "Retail Sales YoY":                    "零售銷售年增率",
    "Consumer Confidence":                 "消費者信心指數",
    "Michigan Consumer Sentiment":         "密西根消費者信心",
    "Michigan Consumer Sentiment Final":   "密西根消費者信心(終值)",
    "Michigan Consumer Sentiment Prel":    "密西根消費者信心(初值)",
    # PMI / 景氣
    "ISM Manufacturing PMI":               "ISM 製造業 PMI",
    "ISM Non-Manufacturing PMI":           "ISM 服務業 PMI",
    "ISM Services PMI":                    "ISM 服務業 PMI",
    "S&P Global Manufacturing PMI":        "S&P 製造業 PMI",
    "S&P Global Services PMI":             "S&P 服務業 PMI",
    "Manufacturing PMI":                   "製造業 PMI",
    "Services PMI":                        "服務業 PMI",
    # Fed
    "Federal Funds Rate":                  "聯邦基金利率",
    "FOMC Meeting Minutes":                "FOMC 會議紀要",
    "Fed Interest Rate Decision":          "Fed 利率決策",
    # 台灣
    "Export Orders YoY":                   "外銷訂單年增率",
    "Exports YoY":                         "出口年增率",
    "Imports YoY":                         "進口年增率",
    "Balance of Trade":                    "貿易差額",
    "Industrial Production YoY":           "工業生產年增率",
    "M2 Money Supply YoY":                 "M2 貨幣供給年增率",
}

# ── 白名單：只放這些事件，其他過濾掉 ──────────────────────────────────
_US_IMPORTANT_TITLES = {
    # 通膨
    "Inflation Rate YoY", "Inflation Rate MoM",
    "Core Inflation Rate YoY", "Core Inflation Rate MoM",
    "CPI YoY", "CPI MoM", "Core CPI YoY", "Core CPI MoM",
    "PPI YoY", "PPI MoM", "Core PPI MoM", "Core PPI YoY",
    "PCE Price Index YoY", "PCE Price Index MoM",
    "Core PCE Price Index YoY", "Core PCE Price Index MoM",
    # 就業
    "Non Farm Payrolls", "Nonfarm Payrolls",
    "Unemployment Rate", "ADP Nonfarm Employment Change",
    "Initial Jobless Claims",
    "Average Hourly Earnings MoM",
    # GDP
    "GDP Growth Rate QoQ", "GDP Growth Rate QoQ 2nd Est", "GDP Growth Rate QoQ Final",
    # 景氣
    "ISM Manufacturing PMI", "ISM Non-Manufacturing PMI", "ISM Services PMI",
    # Fed
    "Fed Interest Rate Decision", "Federal Funds Rate", "FOMC Meeting Minutes",
    # 消費
    "Retail Sales MoM", "Core Retail Sales MoM",
    "Consumer Confidence",
    "Michigan Consumer Sentiment", "Michigan Consumer Sentiment Final",
    "Michigan Consumer Sentiment Prel",
}

# 台灣排除利率類；保留 GDP/通膨/貿易/生產/就業/PMI
_TW_IMPORTANT_TITLES = {
    # GDP
    "GDP Growth Rate YoY", "GDP Growth Rate",
    # 通膨
    "Inflation Rate YoY", "CPI YoY",
    # 貿易
    "Export Orders YoY", "Exports YoY", "Imports YoY", "Balance of Trade",
    # 生產 / 就業
    "Industrial Production YoY", "Unemployment Rate",
    # PMI
    "Manufacturing PMI", "S&P Global Manufacturing PMI",
    # 貨幣供給
    "M2 Money Supply YoY",
}


def _is_important_event(country: str, title: str) -> bool:
    """白名單過濾：只保留高關注度事件"""
    title = (title or "").strip()
    if country == "USD":
        return title in _US_IMPORTANT_TITLES
    if country == "TWD":
        # 台灣排除利率（央行利率決策、貼放款利率等）
        if "interest rate" in title.lower() or "rate decision" in title.lower():
            return False
        return title in _TW_IMPORTANT_TITLES
    return False


def _translate_cal_title(title: str) -> str:
    """回傳中文標題；找不到對照則回傳英文"""
    zh = _CAL_TITLE_ZH.get(title)
    if zh:
        return zh
    # 模糊匹配（title 包含 key 或 key 包含 title）
    for k, v in _CAL_TITLE_ZH.items():
        if k.lower() in title.lower() or title.lower() in k.lower():
            return v
    return title

def _fmt_cal_value(v: str) -> str:
    """格式化日曆數值：>1M 換算為 K/M/B/T，保留原有 % 符號"""
    if not v or v in ("—", "N/A", ""):
        return v
    v = v.strip()
    # 已有單位後綴（%、K、M、B、T）→ 直接回傳
    if v and v[-1].upper() in ('K', 'M', 'B', 'T', '%'):
        return v
    # 嘗試解析純數字（支援負號、小數、逗號千分位）
    try:
        num = float(v.replace(',', ''))
        abs_num = abs(num)
        sign = "-" if num < 0 else ""
        if   abs_num >= 1_000_000_000_000: return f"{sign}{abs_num/1_000_000_000_000:.2f}T"
        elif abs_num >= 1_000_000_000:     return f"{sign}{abs_num/1_000_000_000:.2f}B"
        elif abs_num >= 1_000_000:         return f"{sign}{abs_num/1_000_000:.2f}M"
        elif abs_num >= 10_000:            return f"{sign}{abs_num/1_000:.1f}K"
        else:                              return v
    except:
        return v


def _parse_calendar_events(events_raw: list, tv_actuals: dict = None) -> list:
    """
    解析 ForexFactory 日曆事件
    規則：
      - 僅保留 High impact、目標國家、且有 forecast 數值的事件（移除演講/聲明類）
      - 時間已過且無 actual → is_past=True，前端顯示 ⚠️ 待確認
      - 時間未到 → is_past=False，前端顯示 ⏳
      - 已有 actual → published=True，顯示 ✅ + beat indicator
    """
    TARGET_COUNTRIES = {"USD", "TWD"}
    now_utc = datetime.now(pytz.utc)

    # ── 本週視窗（Taipei 週一 00:00 ~ 下週一 00:00）──
    _now_taipei = now_utc.astimezone(TAIPEI_TZ)
    _week_start_taipei = (_now_taipei - timedelta(days=_now_taipei.weekday())).replace(
        hour=0, minute=0, second=0, microsecond=0)
    _week_end_taipei = _week_start_taipei + timedelta(days=7)
    _week_start_utc = _week_start_taipei.astimezone(pytz.utc)
    _week_end_utc = _week_end_taipei.astimezone(pytz.utc)

    def _in_this_week(ev):
        try:
            dt = datetime.fromisoformat(ev["date"].replace("Z", "+00:00"))
            return _week_start_utc <= dt < _week_end_utc
        except:
            return False

    high = [e for e in events_raw
            if e.get("impact") in ("High", "Medium")
            and e.get("country") in TARGET_COUNTRIES
            and (e.get("forecast") or "").strip()
            and _is_important_event(e.get("country", ""), e.get("title", ""))   # 白名單篩選
            and _in_this_week(e)]                                                # 僅本週（Taipei 週一→週日）

    def _sort_key(e):
        try:
            return datetime.fromisoformat(e["date"].replace("Z", "+00:00"))
        except:
            return datetime.min.replace(tzinfo=pytz.utc)
    high.sort(key=_sort_key)

    results = []
    for e in high:
        if len(results) >= 15:
            break

        dt_str = e.get("date", "")
        is_past = False
        try:
            dt_utc = datetime.fromisoformat(dt_str.replace("Z", "+00:00"))
            dt_taipei = dt_utc.astimezone(TAIPEI_TZ)
            date_fmt = dt_taipei.strftime("%m/%d %H:%M")
            is_past = dt_utc < now_utc
        except:
            date_fmt = dt_str[:10]

        actual   = (e.get("actual")   or "").strip()
        # ForexFactory 未回填時：① TradingView → ② FRED
        if is_past and not actual:
            title = e.get("title", "")
            if tv_actuals:
                actual = _match_tv_actual(title, tv_actuals)
            if not actual:
                actual = _fetch_actual_from_fred(title)

        forecast = (e.get("forecast") or "").strip() or "—"
        previous = (e.get("previous") or "").strip() or "—"

        beat_indicator = ""
        if actual:
            try:
                def _to_num(s):
                    return float(s.replace("%","").replace("K","000").replace("M","000000").strip())
                if forecast != "—":
                    beat_indicator = "▲" if _to_num(actual) > _to_num(forecast) else \
                                     ("▼" if _to_num(actual) < _to_num(forecast) else "")
            except:
                pass

        results.append({
            "date":           date_fmt,
            "country":        e.get("country", ""),
            "title":          _translate_cal_title(e.get("title", "")),
            "forecast":       _fmt_cal_value(forecast),
            "previous":       _fmt_cal_value(previous),
            "actual":         _fmt_cal_value(actual),
            "beat_indicator": beat_indicator,
            "published":      bool(actual),
            "is_past":        is_past and not bool(actual),
        })

    return results


def _fetch_tv_calendar_full(tv_from: str, tv_to: str) -> list:
    """
    從 TradingView 抓完整日曆事件清單（含 forecast + actual）
    用於 ForexFactory 失敗時的備援，回傳已格式化的事件 list
    """
    TARGET_COUNTRIES = {"USD", "TWD"}
    COUNTRY_MAP = {"US": "USD", "TW": "TWD"}
    try:
        resp = requests.get(
            "https://economic-calendar.tradingview.com/events",
            headers={"User-Agent": "Mozilla/5.0", "Origin": "https://www.tradingview.com"},
            params={"from": tv_from, "to": tv_to, "countries": "US,TW"},
            timeout=10,
        )
        if resp.status_code != 200:
            return []
        data = resp.json()
        raw_events = data.get("result", data) if isinstance(data, dict) else data
        if not isinstance(raw_events, list):
            return []

        # 轉換成 _parse_calendar_events 所需的 FF 格式
        now_utc = datetime.now(pytz.utc)
        pseudo_raw = []
        for e in raw_events:
            country_code = COUNTRY_MAP.get(e.get("country", "").upper(), "")
            if country_code not in TARGET_COUNTRIES:
                continue
            if e.get("importance", -1) < 0:
                continue
            forecast_raw = e.get("forecastRaw")
            if forecast_raw is None:
                continue  # 無預測數值
            pseudo_raw.append({
                "title":    e.get("title", ""),
                "country":  country_code,
                "date":     e.get("date", ""),
                "impact":   "High",
                "forecast": str(forecast_raw),
                "previous": str(e.get("previousRaw") or ""),
                "actual":   str(e.get("actualRaw")) if e.get("actualRaw") is not None else "",
            })

        # 直接呼叫解析（tv_actuals 已內嵌在 actual 欄位裡，不需再補）
        return _parse_calendar_events(pseudo_raw, tv_actuals={})
    except Exception as ex:
        logger.warning(f"TradingView full calendar failed: {ex}")
        return []


def fetch_economic_calendar() -> list:
    now_utc = datetime.now(pytz.utc)
    tv_from = (now_utc - timedelta(days=7)).strftime("%Y-%m-%dT00:00:00.000Z")
    tv_to   = (now_utc + timedelta(days=7)).strftime("%Y-%m-%dT23:59:59.000Z")

    # ── 主來源：TradingView（actual 直接內建，不需 title 配對）──
    tv_results = _fetch_tv_calendar_full(tv_from, tv_to)
    if tv_results:
        logger.info(f"TradingView primary returned {len(tv_results)} events")
        try:
            with open(CALENDAR_BACKUP, "w", encoding="utf-8") as f:
                json.dump(tv_results, f, ensure_ascii=False)
        except:
            pass
        return tv_results

    # ── 備援一：ForexFactory + 借 TV actuals 補值 ──
    logger.info("TradingView failed, fallback to ForexFactory")
    tv_actuals = _fetch_tv_actuals(tv_from, tv_to)
    for week in ["thisweek", "nextweek"]:
        try:
            url = f"https://nfs.faireconomy.media/ff_calendar_{week}.json"
            resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=8)
            if resp.status_code != 200:
                continue
            events_raw = resp.json()
            if not events_raw:
                continue
            results = _parse_calendar_events(events_raw, tv_actuals=tv_actuals)
            if results:
                try:
                    with open(CALENDAR_BACKUP, "w", encoding="utf-8") as f:
                        json.dump(results, f, ensure_ascii=False)
                except:
                    pass
                return results
        except Exception as e:
            logger.warning(f"Calendar FF {week} failed: {e}")
            continue

    # ── 備援二：calendar_backup.json（同週才用）──
    try:
        if os.path.exists(CALENDAR_BACKUP):
            with open(CALENDAR_BACKUP, "r", encoding="utf-8") as f:
                cached = json.load(f)
            # 確認備份是本週資料（第一筆日期要在 5 天內）
            if cached:
                first_date = cached[0].get("date", "")
                try:
                    from datetime import datetime as _dt
                    cached_dt = _dt.strptime(first_date, "%m/%d %H:%M")
                    cached_dt = cached_dt.replace(year=now_utc.year)
                    if abs((now_utc.replace(tzinfo=None) - cached_dt).days) <= 7:
                        return cached
                except:
                    pass
    except:
        pass
    return []


def fetch_taiwan_market() -> dict:
    """
    三大法人買賣超（億元）
    策略：TWSE BFI82U 不帶日期 → 自動回最近交易日
    注意：TWSE 對海外 IP（如 Render）可能封鎖，fallback 使用 taiwan_backup.json
          backup 由本機 macro_dashboard_runner.py 每日更新後 push 至 GitHub
    """
    def parse_amt(s):
        try: return int(str(s).replace(",", ""))
        except: return 0

    def yi(val):
        return round(val / 1e8, 1)

    try:
        # 嘗試直接抓 TWSE（台灣 IP 可用，海外可能 timeout）
        url = "https://www.twse.com.tw/rwd/zh/fund/BFI82U?response=json&type=day"
        resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=6)
        data = resp.json()
        if data.get("stat") != "OK" or not data.get("data"):
            raise ValueError("TWSE returned no data")

        rows = data["data"]
        foreign = inv_trust = dealer = total = 0
        for row in rows:
            name = row[0]
            net  = parse_amt(row[3])
            if name.startswith("外資及陸資"):
                foreign = net
            elif name == "投信":
                inv_trust = net
            elif "自營商" in name:
                dealer += net
            elif name == "合計":
                total = net

        result = {
            "foreign": foreign, "foreign_yi": yi(foreign),
            "inv_trust": inv_trust, "inv_trust_yi": yi(inv_trust),
            "dealer": dealer, "dealer_yi": yi(dealer),
            "total": total, "total_yi": yi(total),
            "date": data.get("date", ""),
            "unit": "億元",
            "source": "live",
        }
        result.update(_tw_market_stats())        # v18：漲跌家數（上市＋上櫃）／融資餘額圖
        result.update(_tw_inst_flow(result))     # v20：每日三大法人買賣超圖（取代成交金額圖）
        # 成功就更新 backup
        try:
            with open(TAIWAN_BACKUP, "w", encoding="utf-8") as f:
                json.dump(result, f, ensure_ascii=False)
        except:
            pass
        return result

    except Exception as e:
        logger.warning(f"Taiwan TWSE live failed ({e})，改用 backup")
        # fallback：用 github push 進來的 backup（由本機每日更新）
        try:
            if os.path.exists(TAIWAN_BACKUP):
                with open(TAIWAN_BACKUP, "r", encoding="utf-8") as f:
                    result = json.load(f)
                result["source"] = "backup"
                return result
        except:
            pass
        return None


# ============================================================
# fetch_all + cache
# ============================================================

def fetch_all() -> dict:
    if os.path.exists(CACHE_FILE):
        try:
            with open(CACHE_FILE, "r") as f:
                cache = json.load(f)
            cache_time = datetime.fromisoformat(cache["timestamp"])
            if (datetime.now() - cache_time).total_seconds() < CACHE_TTL_HOURS * 3600:
                logger.info("Returning cached data")
                return cache["data"]
        except:
            pass

    logger.info("Fetching fresh data...")

    fx_data     = fetch_fx_data();         fx_ts    = _now_taipei()
    tech_data   = fetch_spx_technical();  tech_ts   = _now_taipei()
    cb_data     = fetch_cb_rates();        cb_ts    = _now_taipei()
    indices     = fetch_index_data();   indices_ts  = _now_taipei()
    fg          = fetch_fear_greed();   fg_ts       = _now_taipei()
    pc_ratio    = fetch_put_call_ratio()
    risk_gauges = fetch_risk_gauges()
    comm_data   = fetch_commodity_data(); comm_ts   = _now_taipei()
    crypto_data = fetch_crypto_data(); crypto_ts    = _now_taipei()
    tw_data     = fetch_taiwan_market(); tw_ts      = _now_taipei()
    cal_data    = fetch_economic_calendar(); cal_ts  = _now_taipei()

    # 提取 VIX 給情緒解釋用
    vix_item = next((i for i in indices if i.get("is_vix")), None)
    vix_price = vix_item["price"] if vix_item else None
    vix_chg   = vix_item["change_pct"] if vix_item else None

    # VIX 近 1 個月走勢（取代原 Put/Call 近 N 日走勢圖）
    vix_history = _get_history(VIX_TICKER, "1mo")

    # 合併原物料 + 加密貨幣，按漲跌幅排序後傳入 commentary
    all_comm = comm_data["items"] + crypto_data
    all_comm_sorted = sorted(all_comm, key=lambda x: x.get("change_pct") or -999, reverse=True)
    combined_commentary = _commodity_commentary(all_comm_sorted)

    # v14：解說改放在各自日 K 下方（每檔一段）
    _cm_notes = _commodity_notes(comm_data["items"] + crypto_data)
    for _item in comm_data["items"] + crypto_data:
        _s = _cm_notes.get(_item["name"], [])
        _item["note"] = "；".join(_s) + "。" if _s else ""
    for _k, _v in _tech_notes(tech_data).items():
        tech_data[_k]["note"] = _v

    # 台灣三大法人：用 TWSE 資料日期
    if tw_data and tw_data.get("date"):
        d = tw_data["date"]
        try:
            tw_ts = f"{d[:4]}/{d[4:6]}/{d[6:]}（TWSE）"
        except:
            pass

    data = {
        "fx":            fx_data["items"],
        "fx_commentary": fx_data["commentary"],
        "fx_updated_at": fx_ts,
        "spx_tech":          tech_data,
        "tech_commentary":   _tech_commentary(tech_data),
        "spx_tech_updated_at": tech_ts,
        "cb_rates":      cb_data,
        "cb_rates_updated_at": cb_ts,
        "cb_calendar":   build_cb_calendar(cal_data),
        "indices":            indices,
        "indices_commentary": _index_commentary(indices),
        "indices_updated_at": indices_ts,
        "commodities":        comm_data["items"],
        "crypto":             crypto_data,
        "commodities_commentary": combined_commentary,
        "commodities_updated_at": comm_ts,
        "crypto_updated_at":  crypto_ts,
        "fear_greed":    fg,
        "put_call_ratio": pc_ratio,
        "vix_history":   vix_history,
        "risk_gauges":   risk_gauges,
        "sentiment_commentary": _sentiment_commentary(vix_price, vix_chg, pc_ratio)
            + ("<br>" + "｜".join(f"{g['name']} {g['value_fmt']}{g['unit']}（{g['label']}）" for g in risk_gauges) + "。"
               if risk_gauges else ""),
        "fg_updated_at": fg_ts,
        "calendar":             cal_data,
        "calendar_commentary":  _calendar_commentary(cal_data),
        "calendar_updated_at":  cal_ts,
        "taiwan":             tw_data,
        "taiwan_commentary":  _taiwan_commentary(tw_data),
        "taiwan_updated_at":  tw_ts,
        "geopolitics":   _resolve_geo(fetch_geopolitics(), comm_data["items"] + crypto_data
                                      + [i for i in indices if not i.get("is_vix")] + fx_data["items"]),
        "updated_at":    _now_taipei(),
        "market_date":   _get_last_trading_day(),
    }

    try:
        with open(CACHE_FILE, "w") as f:
            json.dump({"timestamp": datetime.now().isoformat(), "data": data}, f, ensure_ascii=False)
    except:
        pass

    return data


def _now_taipei() -> str:
    """回傳當前台北時間字串，格式：YYYY/MM/DD HH:MM"""
    return datetime.now(TAIPEI_TZ).strftime("%Y/%m/%d %H:%M")


def _get_last_trading_day() -> str:
    now = datetime.now()
    wd = now.weekday()
    if wd == 5:
        last = now - timedelta(days=1)
    elif wd == 6:
        last = now - timedelta(days=2)
    else:
        last = now
    return last.strftime("%Y/%m/%d")


def clear_cache():
    if os.path.exists(CACHE_FILE):
        os.remove(CACHE_FILE)
