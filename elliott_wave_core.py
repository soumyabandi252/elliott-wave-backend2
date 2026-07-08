# ══════════════════════════════════════════════════════════════════
# ELLIOTT WAVE MASTER WORKBOOK SCREENER — CUSTOM TICKER LIST ONLY
#
# Scans ONLY the tickers you define in CUSTOM_TICKERS.
# No U.S. exchange universe fetch. No SP500/NASDAQ/DOW/Russell scan.
#
# OUTPUT:  Elliott_Wave_CUSTOM_Master_Workbook.xlsx
# INSTALL: pip install yfinance pandas numpy openpyxl requests
# RUN:     python elliott_wave_CUSTOM.py
#
# CHANGE ONLY:
#   CUSTOM_TICKERS      = your list of tickers
#   CUSTOM_UNIVERSE_NAME = label shown in Excel tab headers
#   SCRIPT_DIR           = where to save the output file
# ══════════════════════════════════════════════════════════════════

# ══════════════════════════════════════════════════════════════════
# ELLIOTT WAVE MASTER WORKBOOK SCREENER — CUSTOM TICKER LIST
#
# OUTPUT:
#   Elliott_Wave_CUSTOM_Master_Workbook.xlsx
#   ├── Cheat_Sheet
#   ├── Tomorrow_Buys
#   ├── LongTerm_Buys
#   ├── MidTerm_Buys
#   ├── ShortTerm_Buys
#   ├── LongTerm
#   ├── MidTerm
#   ├── ShortTerm
#   └── All_3_Bullish
#
# INSTALL:
#   pip install yfinance pandas numpy openpyxl
#
# RUN:
#   python elliott_wave_custom_tickers.py
#
# CHANGE ONLY THESE INPUTS (see USER INPUTS section below):
#   CUSTOM_TICKERS = ["AAPL", "TSLA", ...]
#   CUSTOM_UNIVERSE_NAME = "My Watchlist"
#   OUTPUT_FILENAME = None
# ══════════════════════════════════════════════════════════════════

import requests
import yfinance as yf
import pandas as pd
import numpy as np
from io import StringIO
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
import os
from concurrent.futures import ThreadPoolExecutor, as_completed

import json
import os
import yfinance as yf

FUNDAMENTALS_FILE = "fundamentals_history.json"

_FUNDAMENTALS_HISTORY_CACHE = None
_FUNDAMENTALS_HISTORY_DIRTY = False

def _load_fundamentals_history():
    global _FUNDAMENTALS_HISTORY_CACHE
    if _FUNDAMENTALS_HISTORY_CACHE is None:
        history = {}
        if os.path.exists(FUNDAMENTALS_FILE):
            with open(FUNDAMENTALS_FILE, "r") as f:
                try:
                    history = json.load(f)
                except:
                    pass
        _FUNDAMENTALS_HISTORY_CACHE = history
    return _FUNDAMENTALS_HISTORY_CACHE

def _flush_fundamentals_history():
    global _FUNDAMENTALS_HISTORY_DIRTY
    if _FUNDAMENTALS_HISTORY_DIRTY and _FUNDAMENTALS_HISTORY_CACHE is not None:
        with open(FUNDAMENTALS_FILE, "w") as f:
            json.dump(_FUNDAMENTALS_HISTORY_CACHE, f, indent=4)
        _FUNDAMENTALS_HISTORY_DIRTY = False

def get_fundamental_status_with_history(ticker):
    global _FUNDAMENTALS_HISTORY_DIRTY
    try:
        tkr = yf.Ticker(ticker)
        info = tkr.info
        roe = info.get('returnOnEquity', 0)
        pm = info.get('profitMargins', 0)
        rg = info.get('revenueGrowth', 0)

        roe = roe if roe is not None else 0
        pm = pm if pm is not None else 0
        rg = rg if rg is not None else 0

        is_strong = (roe > 0) and (pm > 0) and (rg > 0)
        current_status = "Yes" if is_strong else "No"
    except:
        current_status = "Unknown"

    history = _load_fundamentals_history()

    previous_status = history.get(ticker, current_status)

    if current_status != previous_status and current_status != "Unknown":
        history[ticker] = current_status
        _FUNDAMENTALS_HISTORY_DIRTY = True
        _flush_fundamentals_history()
        return f"{current_status} (Changed from {previous_status})"

    if current_status != "Unknown":
        history[ticker] = current_status
        _FUNDAMENTALS_HISTORY_DIRTY = True
        _flush_fundamentals_history()

    return current_status

warnings.filterwarnings("ignore")

END_DATE = datetime.today()

# ────────────────────────────────────────────────────────────────
# USER INPUTS — CHANGE ONLY THESE
# ────────────────────────────────────────────────────────────────

# ── ADD YOUR TICKERS HERE ────────────────────────────────────────
CUSTOM_TICKERS = [
    "AAPL", "TSLA", "NVDA", "MSFT", "AMZN",
    "GOOGL", "META", "DELL", "AMD", "NFLX",  
"TSLA", "NFLX", "FISV", "JD",   "PYPL", "STNG", "MRNA",
    "NVDA", "MSFT", "AMZN", "BABA", "FNUC", "UPS",  "TGT",  "UNH",
    "NKE",  "SOFI", "AVGO", "GRAB", "PFE","T"
]

# ── OPTIONAL: give your list a name ─────────────────────────────
CUSTOM_UNIVERSE_NAME = "My Watchlist"   # shown in Excel tab headers
CUSTOM_UNIVERSE_CODE = "CUSTOM"         # used in output filename

#OUTPUT_FILENAME = None   # None = auto → Elliott_Wave_CUSTOM_Master_Workbook.xlsx
SCRIPT_DIR = os.environ.get("SCRIPT_DIR", os.path.dirname(os.path.abspath(__file__)))
OUTPUT_FILENAME = os.path.join(SCRIPT_DIR, f"Elliott_Wave_{CUSTOM_UNIVERSE_CODE}_Master_Workbook.xlsx")
# Pivot settings
PIVOT_LEFT_BARS = 5
PIVOT_RIGHT_BARS = 5
PIVOT_NEAR_BARS = 2   # confirmed pivot in last 2 bars or nearby

HEADERS = {
    "User-Agent": "ElliottWaveIndexScreener/1.0 (contact: local-script; educational use)"
}


# ────────────────────────────────────────────────────────────────
# UNIVERSE FETCH HELPERS
# ────────────────────────────────────────────────────────────────
def normalize_ticker_series(s):
    return s.astype(str).str.replace(".", "-", regex=False).str.strip()

def fetch_wikipedia_api_tables(page_title):
    api_url = (
        "https://en.wikipedia.org/w/api.php"
        f"?action=parse&page={page_title}&prop=text&formatversion=2&format=json"
    )
    r = requests.get(api_url, headers=HEADERS, timeout=30)
    r.raise_for_status()
    data = r.json()
    html = data.get("parse", {}).get("text", "")
    if not html:
        raise RuntimeError(f"Wikimedia API returned no parse text for {page_title}.")
    return pd.read_html(StringIO(html))

def fetch_html_tables(url):
    r = requests.get(url, headers=HEADERS, timeout=30)
    r.raise_for_status()
    return pd.read_html(StringIO(r.text))


# ────────────────────────────────────────────────────────────────
# S&P 500 AUTO-FETCH
# ────────────────────────────────────────────────────────────────
def get_sp500_constituents():
    api_url = (
        "https://en.wikipedia.org/w/api.php"
        "?action=parse"
        "&page=List_of_S%26P_500_companies"
        "&prop=text"
        "&formatversion=2"
        "&format=json"
    )

    direct_url = "https://en.wikipedia.org/wiki/List_of_S%26P_500_companies"

    last_error = None

    try:
        r = requests.get(api_url, headers=HEADERS, timeout=30)
        r.raise_for_status()
        data = r.json()

        html = data.get("parse", {}).get("text", "")
        if html:
            tables = pd.read_html(StringIO(html))
            for df in tables:
                if "Symbol" in df.columns:
                    sp500 = df.copy()
                    break
            else:
                raise RuntimeError("API HTML returned, but no table with 'Symbol' column found.")
        else:
            raise RuntimeError("Wikimedia API returned no parse text.")

        sp500 = sp500.rename(columns={
            "Symbol": "Ticker",
            "Security": "Company",
            "GICS Sector": "Sector",
            "GICS Sub-Industry": "SubIndustry"
        })

        sp500["Ticker"] = normalize_ticker_series(sp500["Ticker"])

        keep_cols = [c for c in ["Ticker", "Company", "Sector", "SubIndustry"] if c in sp500.columns]
        sp500 = sp500[keep_cols].dropna(subset=["Ticker"]).reset_index(drop=True)

        if len(sp500) < 400:
            raise RuntimeError(f"Parsed too few constituents from API source: {len(sp500)}")

        return sp500

    except Exception as e:
        last_error = f"API method failed: {e}"

    try:
        r = requests.get(direct_url, headers=HEADERS, timeout=30)
        r.raise_for_status()
        tables = pd.read_html(StringIO(r.text))

        sp500 = None
        for df in tables:
            if "Symbol" in df.columns:
                sp500 = df.copy()
                break

        if sp500 is None:
            raise RuntimeError("Direct page returned, but no table with 'Symbol' column found.")

        sp500 = sp500.rename(columns={
            "Symbol": "Ticker",
            "Security": "Company",
            "GICS Sector": "Sector",
            "GICS Sub-Industry": "SubIndustry"
        })

        sp500["Ticker"] = normalize_ticker_series(sp500["Ticker"])

        keep_cols = [c for c in ["Ticker", "Company", "Sector", "SubIndustry"] if c in sp500.columns]
        sp500 = sp500[keep_cols].dropna(subset=["Ticker"]).reset_index(drop=True)

        if len(sp500) < 400:
            raise RuntimeError(f"Parsed too few constituents from direct source: {len(sp500)}")

        return sp500

    except Exception as e:
        last_error = f"{last_error} | Direct method failed: {e}"

    raise RuntimeError(f"Unable to fetch S&P 500 constituents. {last_error}")


# ────────────────────────────────────────────────────────────────
# NASDAQ-100
# ────────────────────────────────────────────────────────────────
def get_nasdaq100_constituents():
    tables = fetch_html_tables("https://en.wikipedia.org/wiki/Nasdaq-100")

    for df in tables:
        cols = [str(c) for c in df.columns]
        if "Ticker" in cols and ("Company" in cols or "Name" in cols):
            out = df.copy()
            if "Name" in out.columns and "Company" not in out.columns:
                out = out.rename(columns={"Name": "Company"})
            if "Sector" not in out.columns:
                out["Sector"] = out["GICS Sector"] if "GICS Sector" in out.columns else ""
            if "SubIndustry" not in out.columns:
                out["SubIndustry"] = out["GICS Sub-Industry"] if "GICS Sub-Industry" in out.columns else ""
            out["Ticker"] = normalize_ticker_series(out["Ticker"])
            return out[["Ticker", "Company", "Sector", "SubIndustry"]].dropna(subset=["Ticker"]).reset_index(drop=True)

    raise RuntimeError("Nasdaq-100 table not found.")


# ────────────────────────────────────────────────────────────────
# DOW 30
# ────────────────────────────────────────────────────────────────
def get_dow30_constituents():
    tables = fetch_html_tables("https://en.wikipedia.org/wiki/Dow_Jones_Industrial_Average")

    for df in tables:
        cols = [str(c) for c in df.columns]
        if "Symbol" in cols and "Company" in cols:
            out = df.rename(columns={"Symbol": "Ticker"}).copy()
            if "Sector" not in out.columns:
                out["Sector"] = ""
            if "SubIndustry" not in out.columns:
                out["SubIndustry"] = ""
            out["Ticker"] = normalize_ticker_series(out["Ticker"])
            return out[["Ticker", "Company", "Sector", "SubIndustry"]].dropna(subset=["Ticker"]).reset_index(drop=True)

    raise RuntimeError("Dow 30 table not found.")


# ────────────────────────────────────────────────────────────────
# RUSSELL 1000
# ────────────────────────────────────────────────────────────────
def get_russell1000_constituents():
    tables = fetch_html_tables("https://en.wikipedia.org/wiki/Russell_1000_Index")

    for df in tables:
        cols = [str(c) for c in df.columns]
        if "Company" in cols and "Ticker" in cols:
            out = df.copy()
            if "Sector" not in out.columns:
                out["Sector"] = ""
            if "SubIndustry" not in out.columns:
                out["SubIndustry"] = ""
            out["Ticker"] = normalize_ticker_series(out["Ticker"])
            return out[["Ticker", "Company", "Sector", "SubIndustry"]].dropna(subset=["Ticker"]).reset_index(drop=True)

    raise RuntimeError("Russell 1000 table not found.")


# ────────────────────────────────────────────────────────────────
# S&P 400
# ────────────────────────────────────────────────────────────────
def get_sp400_constituents():
    tables = fetch_html_tables("https://en.wikipedia.org/wiki/S%26P_400")

    for df in tables:
        cols = [str(c) for c in df.columns]
        if "Symbol" in cols and "Security" in cols:
            out = df.rename(columns={
                "Symbol": "Ticker",
                "Security": "Company",
                "GICS Sector": "Sector",
                "GICS Sub-Industry": "SubIndustry"
            }).copy()
            out["Ticker"] = normalize_ticker_series(out["Ticker"])
            return out[["Ticker", "Company", "Sector", "SubIndustry"]].dropna(subset=["Ticker"]).reset_index(drop=True)

    raise RuntimeError("S&P 400 table not found.")


# ────────────────────────────────────────────────────────────────
# S&P 600
# ────────────────────────────────────────────────────────────────
def get_sp600_constituents():
    tables = fetch_html_tables("https://en.wikipedia.org/wiki/S%26P_600")

    for df in tables:
        cols = [str(c) for c in df.columns]
        if "Symbol" in cols and ("Company" in cols or "Security" in cols):
            out = df.copy()
            if "Security" in out.columns and "Company" not in out.columns:
                out = out.rename(columns={"Security": "Company"})
            out = out.rename(columns={"Symbol": "Ticker"})
            if "Sector" not in out.columns:
                out["Sector"] = out["GICS Sector"] if "GICS Sector" in out.columns else ""
            if "SubIndustry" not in out.columns:
                out["SubIndustry"] = out["GICS Sub-Industry"] if "GICS Sub-Industry" in out.columns else ""
            out["Ticker"] = normalize_ticker_series(out["Ticker"])
            return out[["Ticker", "Company", "Sector", "SubIndustry"]].dropna(subset=["Ticker"]).reset_index(drop=True)

    raise RuntimeError("S&P 600 table not found.")


# ────────────────────────────────────────────────────────────────
# NASDAQ BROAD LIST
# ────────────────────────────────────────────────────────────────
def get_nasdaq_listed_common():
    url = "https://www.nasdaqtrader.com/dynamic/SymDir/nasdaqlisted.txt"
    r = requests.get(url, headers=HEADERS, timeout=30)
    r.raise_for_status()

    lines = r.text.splitlines()
    rows = [line.split("|") for line in lines if "|" in line]
    df = pd.DataFrame(rows[1:], columns=rows[0])

    df = df[df["Symbol"] != "File Creation Time"].copy()
    df = df[df["ETF"] == "N"].copy()
    df["Ticker"] = normalize_ticker_series(df["Symbol"])
    df["Company"] = df["Security Name"]
    df["Sector"] = ""
    df["SubIndustry"] = ""

    return df[["Ticker", "Company", "Sector", "SubIndustry"]].dropna(subset=["Ticker"]).reset_index(drop=True)


def get_nasdaq_composite_proxy():
    return get_nasdaq_listed_common()


def get_nasdaq1000_proxy():
    base = get_nasdaq_listed_common()
    caps = []

    for i, ticker in enumerate(base["Ticker"].tolist(), start=1):
        try:
            info = yf.Ticker(ticker).fast_info
            caps.append((ticker, info.get("marketCap", None)))
        except Exception:
            caps.append((ticker, None))

        if i % 250 == 0:
            print(f"Ranking Nasdaq universe by market cap: {i}/{len(base)}", end="\r")

    cap_df = pd.DataFrame(caps, columns=["Ticker", "MarketCap"]).dropna()
    top = cap_df.sort_values("MarketCap", ascending=False).head(1000)[["Ticker"]]
    out = base.merge(top, on="Ticker", how="inner").reset_index(drop=True)
    return out


# ────────────────────────────────────────────────────────────────
# RUSSELL 2000 / IWM PROXY
# ────────────────────────────────────────────────────────────────
def get_russell2000_proxy():
    return get_sp600_constituents()

def get_iwm_proxy():
    return get_russell2000_proxy()


# ────────────────────────────────────────────────────────────────
# TOTAL U.S. PROXY
# ────────────────────────────────────────────────────────────────
def get_total_us_proxy():
    sp500 = get_sp500_constituents()
    sp400 = get_sp400_constituents()
    sp600 = get_sp600_constituents()
    nasdaq = get_nasdaq_listed_common()

    out = pd.concat([sp500, sp400, sp600, nasdaq], ignore_index=True)
    out = out.drop_duplicates(subset=["Ticker"]).reset_index(drop=True)
    return out


# ────────────────────────────────────────────────────────────────
# UNIVERSE ROUTER
# ────────────────────────────────────────────────────────────────
def get_universe(choice):
    choice = str(choice).upper().strip()

    if choice == "SP500":
        return "S&P 500", "SP500", get_sp500_constituents()
    elif choice == "NASDAQ100":
        return "Nasdaq-100", "NASDAQ100", get_nasdaq100_constituents()
    elif choice == "DOW30":
        return "Dow 30", "DOW30", get_dow30_constituents()
    elif choice == "RUSSELL1000":
        return "Russell 1000", "RUSSELL1000", get_russell1000_constituents()
    elif choice == "RUSSELL2000":
        return "Russell 2000 Proxy", "RUSSELL2000", get_russell2000_proxy()
    elif choice == "IWM":
        return "IWM / Russell 2000 Proxy", "IWM", get_iwm_proxy()
    elif choice == "SP400":
        return "S&P 400", "SP400", get_sp400_constituents()
    elif choice == "SP600":
        return "S&P 600", "SP600", get_sp600_constituents()
    elif choice == "NASDAQ_COMPOSITE":
        return "Nasdaq Composite Proxy", "NASDAQ_COMPOSITE", get_nasdaq_composite_proxy()
    elif choice == "NASDAQ1000":
        return "Nasdaq-1000 Proxy", "NASDAQ1000", get_nasdaq1000_proxy()
    elif choice == "TOTAL_US":
        return "Total U.S. Proxy", "TOTAL_US", get_total_us_proxy()
    else:
        raise ValueError(
            "Unsupported INDEX_CHOICE. Use one of: "
            "SP500, NASDAQ100, DOW30, RUSSELL1000, RUSSELL2000, IWM, "
            "SP400, SP600, NASDAQ_COMPOSITE, NASDAQ1000, TOTAL_US"
        )


# ────────────────────────────────────────────────────────────────
# DATA DOWNLOAD
# ────────────────────────────────────────────────────────────────
def download_data(ticker, days, interval="1d"):
    start = END_DATE - timedelta(days=days)
    try:
        df = yf.download(
            ticker,
            start=start,
            end=END_DATE,
            interval=interval,
            progress=False,
            auto_adjust=True,
            threads=False
        )

        if df.empty or len(df) < 30:
            return None

        df.columns = [c[0] if isinstance(c, tuple) else c for c in df.columns]
        needed = ["Open", "High", "Low", "Close", "Volume"]

        if not all(col in df.columns for col in needed):
            return None

        return df[needed].dropna()

    except Exception:
        return None




def download_data_monthly(ticker, years=10):
    """Download monthly OHLCV data for ultra-long-term EW analysis."""
    start = END_DATE - timedelta(days=365 * years)
    try:
        df = yf.download(
            ticker,
            start=start,
            end=END_DATE,
            interval="1mo",
            progress=False,
            auto_adjust=True,
            threads=False
        )
        if df.empty or len(df) < 12:
            return None
        df.columns = [c[0] if isinstance(c, tuple) else c for c in df.columns]
        needed = ["Open", "High", "Low", "Close", "Volume"]
        if not all(col in df.columns for col in needed):
            return None
        return df[needed].dropna()
    except Exception:
        return None

# ────────────────────────────────────────────────────────────────
# INDICATORS
# ────────────────────────────────────────────────────────────────
def ema(arr, period):
    return pd.Series(arr).ewm(span=period, adjust=False).mean().values

def rsi_calc(arr, period=14):
    delta = np.diff(arr)
    gains = np.where(delta > 0, delta, 0)
    losses = np.where(delta < 0, -delta, 0)
    avg_gain = pd.Series(gains).ewm(alpha=1/period, adjust=False).mean().values  # Wilder RMA
    avg_loss = pd.Series(losses).ewm(alpha=1/period, adjust=False).mean().values  # Wilder RMA
    rs = avg_gain / (avg_loss + 1e-10)
    return 100 - 100 / (1 + rs)

def macd_calc(arr, fast=12, slow=26, signal=9):
    fast_ema = pd.Series(arr).ewm(span=fast, adjust=False).mean()
    slow_ema = pd.Series(arr).ewm(span=slow, adjust=False).mean()
    macd_line = fast_ema - slow_ema
    signal_line = macd_line.ewm(span=signal, adjust=False).mean()
    hist = macd_line - signal_line
    return macd_line.values, signal_line.values, hist.values

def obv_calc(close, volume):
    close = np.asarray(close, dtype=float)
    volume = np.asarray(volume, dtype=float)
    if len(close) == 0:
        return np.array([])
    direction = np.sign(np.diff(close))
    signed_vol = direction * volume[1:]
    obv = np.concatenate(([0.0], np.cumsum(signed_vol)))
    return obv

def fmt_price(x):
    try:
        return round(float(x), 2)
    except Exception:
        return None


# ────────────────────────────────────────────────────────────────
# PIVOT DETECTION (Pine-style confirmed pivots)
# ────────────────────────────────────────────────────────────────
def detect_confirmed_pivots(df, left_bars=5, right_bars=5):
    if df is None or len(df) < left_bars + right_bars + 3:
        return pd.DataFrame(columns=[
            "PivotType", "PivotBar", "ConfirmBar",
            "PivotDate", "ConfirmDate", "PivotPrice"
        ])

    highs = df["High"].values
    lows = df["Low"].values
    idx = df.index
    n = len(df)
    win = left_bars + right_bars + 1

    from numpy.lib.stride_tricks import sliding_window_view
    hi_windows = sliding_window_view(highs, win)
    lo_windows = sliding_window_view(lows, win)

    center_idx = np.arange(left_bars, n - right_bars)
    center_highs = highs[center_idx]
    center_lows = lows[center_idx]

    is_pivot_high = (center_highs == hi_windows.max(axis=1)) & \
                    (np.sum(hi_windows == center_highs[:, None], axis=1) == 1)
    is_pivot_low = (center_lows == lo_windows.min(axis=1)) & \
                   (np.sum(lo_windows == center_lows[:, None], axis=1) == 1)

    confirm_idx = center_idx + right_bars
    rows = []

    hi_positions = center_idx[is_pivot_high]
    hi_confirms = confirm_idx[is_pivot_high]
    for i, ci in zip(hi_positions, hi_confirms):
        rows.append({
            "PivotType": "HIGH",
            "PivotBar": int(i),
            "ConfirmBar": int(ci),
            "PivotDate": idx[i],
            "ConfirmDate": idx[ci],
            "PivotPrice": float(highs[i]),
        })

    lo_positions = center_idx[is_pivot_low]
    lo_confirms = confirm_idx[is_pivot_low]
    for i, ci in zip(lo_positions, lo_confirms):
        rows.append({
            "PivotType": "LOW",
            "PivotBar": int(i),
            "ConfirmBar": int(ci),
            "PivotDate": idx[i],
            "ConfirmDate": idx[ci],
            "PivotPrice": float(lows[i]),
        })

    return pd.DataFrame(rows)


def recent_pivot_summary(df, left_bars=5, right_bars=5, near_bars=2):
    out = {
        "Pivot_Low": "",
        "Pivot_Low_Date": "",
        "Pivot_Low_Price": "",
        "Pivot_Low_Bars_Ago": "",
        "Pivot_High": "",
        "Pivot_High_Date": "",
        "Pivot_High_Price": "",
        "Pivot_High_Bars_Ago": "",
    }

    piv = detect_confirmed_pivots(df, left_bars=left_bars, right_bars=right_bars)
    if piv.empty:
        return out

    last_bar_num = len(df) - 1

    lows = piv[piv["PivotType"] == "LOW"].copy()
    highs = piv[piv["PivotType"] == "HIGH"].copy()

    if not lows.empty:
        lows["BarsAgoFromConfirmation"] = last_bar_num - lows["ConfirmBar"]
        recent_lows = lows[lows["BarsAgoFromConfirmation"] <= near_bars].sort_values("ConfirmBar", ascending=False)
        if not recent_lows.empty:
            r = recent_lows.iloc[0]
            out["Pivot_Low"] = "YES"
            out["Pivot_Low_Date"] = str(pd.to_datetime(r["PivotDate"]).date())
            out["Pivot_Low_Price"] = round(float(r["PivotPrice"]), 2)
            out["Pivot_Low_Bars_Ago"] = int(r["BarsAgoFromConfirmation"])

    if not highs.empty:
        highs["BarsAgoFromConfirmation"] = last_bar_num - highs["ConfirmBar"]
        recent_highs = highs[highs["BarsAgoFromConfirmation"] <= near_bars].sort_values("ConfirmBar", ascending=False)
        if not recent_highs.empty:
            r = recent_highs.iloc[0]
            out["Pivot_High"] = "YES"
            out["Pivot_High_Date"] = str(pd.to_datetime(r["PivotDate"]).date())
            out["Pivot_High_Price"] = round(float(r["PivotPrice"]), 2)
            out["Pivot_High_Bars_Ago"] = int(r["BarsAgoFromConfirmation"])

    return out


# ────────────────────────────────────────────────────────────────
# GUIDANCE
# ────────────────────────────────────────────────────────────────
def wave_guidance(state, close, f382, f500, f618, f786, f100, f161, hi52, lo52, m20, m50, m200):
    s = str(state).upper()

    current_target = None
    ideal_entry = None
    pullback_zone = None
    stop_loss = None
    extension_target = None
    invalidation = None
    if_extended_then = ""
    beginner_note = ""
    trade_quality = ""

    if "WAVE 2" in s:
        current_target = hi52
        ideal_entry = f618
        pullback_zone = f"{fmt_price(f618)} - {fmt_price(f786)}"
        stop_loss = f100
        invalidation = f100
        extension_target = hi52 + (hi52 - lo52) * 0.272
        if_extended_then = (
            f"If price rebounds strongly from this correction, first target is the old high near {fmt_price(hi52)}. "
            f"If momentum expands further, the move can extend toward {fmt_price(extension_target)}."
        )
        beginner_note = (
            "This is one of the best beginner-style entries because you are buying a pullback, not chasing a rally. "
            "Enter near the zone and keep the stop below invalidation."
        )
        trade_quality = "HIGH QUALITY DIP BUY"

    elif "ACCUMULATION" in s or "CAPITULATION" in s:
        current_target = hi52
        ideal_entry = f500 if "ACCUMULATION" in s else close
        pullback_zone = f"{fmt_price(f500)} - {fmt_price(f618)}"
        stop_loss = lo52
        invalidation = lo52
        extension_target = hi52 + (hi52 - lo52) * 0.618
        if_extended_then = (
            f"If the stock truly starts a new cycle, it can reclaim the old high and later extend toward {fmt_price(extension_target)}."
        )
        beginner_note = (
            "This is an early-cycle opportunity. It can be rewarding, but it may not move immediately. "
            "Start small and only add after price confirms strength."
        )
        trade_quality = "EARLY OPPORTUNITY"

    elif "WAVE 3" in s or "3RD OF 3RD" in s or "BREAKOUT" in s:
        current_target = f161 if f161 is not None else hi52
        ideal_entry = m20 if close > m20 else close
        pullback_zone = f"{fmt_price(m20)} - {fmt_price(m50)}"
        stop_loss = m50
        invalidation = m50
        extension_target = hi52 + (hi52 - lo52) * 0.618
        if_extended_then = (
            f"If this Wave 3 becomes extended, price can run beyond the normal target and push toward {fmt_price(extension_target)}."
        )
        beginner_note = (
            "This is usually the strongest trend phase. Beginners should avoid buying after a giant green candle. "
            "Wait for a pullback toward the 20 EMA or 50 EMA."
        )
        trade_quality = "TREND FOLLOWING — VERY GOOD"

    elif "TRIANGLE" in s:
        current_target = hi52
        ideal_entry = close
        pullback_zone = f"{fmt_price(f382)} - {fmt_price(f500)}"
        stop_loss = f618
        invalidation = f618
        extension_target = f161
        if_extended_then = (
            f"If the triangle resolves upward with volume, the thrust can first target {fmt_price(hi52)} and then possibly extend toward {fmt_price(f161)}."
        )
        beginner_note = "Do not force a trade inside a tight range. Wait for breakout confirmation."
        trade_quality = "WAIT FOR CONFIRMATION"

    elif "WAVE 5" in s or "LATE BULL" in s:
        current_target = hi52
        ideal_entry = ""
        pullback_zone = f"{fmt_price(m20)} - {fmt_price(m50)}"
        stop_loss = m50
        invalidation = m50
        extension_target = hi52 + (hi52 - lo52) * 0.272
        if_extended_then = (
            f"Wave 5 can still extend toward {fmt_price(extension_target)}, but the risk/reward is worse and reversals can happen quickly."
        )
        beginner_note = "This is not the safest fresh entry for a beginner. Better to protect profits or wait for the next correction."
        trade_quality = "LOWER QUALITY — DO NOT CHASE"

    elif "BLOWOFF" in s or "TRAP" in s or "BEAR" in s or "EXIT" in s:
        current_target = m50
        ideal_entry = ""
        pullback_zone = ""
        stop_loss = ""
        invalidation = ""
        extension_target = m200
        if_extended_then = "This is not a healthy bullish extension setup. If weakness continues, price may retrace deeper toward major support."
        beginner_note = "Avoid fresh buying here. Let the chart reset and wait for a cleaner setup."
        trade_quality = "AVOID NEW ENTRY"

    else:
        current_target = hi52
        ideal_entry = f500
        pullback_zone = f"{fmt_price(f500)} - {fmt_price(f618)}"
        stop_loss = f786
        invalidation = f100
        extension_target = f161
        if_extended_then = f"If bullish momentum improves, price may move toward {fmt_price(f161)}. If it breaks invalidation, wait for a better setup."
        beginner_note = "This setup is not fully mature yet. Wait for either a clearer pullback or a confirmed breakout."
        trade_quality = "MEDIUM / WAIT"

    return {
        "Current_Wave_Target": fmt_price(current_target) if current_target != "" else "",
        "Ideal_Entry_Price": fmt_price(ideal_entry) if ideal_entry not in ["", None] else "",
        "Pullback_Buy_Zone": pullback_zone,
        "Stop_Loss": fmt_price(stop_loss) if stop_loss not in ["", None] else "",
        "Invalidation_Level": fmt_price(invalidation) if invalidation not in ["", None] else "",
        "Extension_Target": fmt_price(extension_target) if extension_target not in ["", None] else "",
        "If_Extended_Then": if_extended_then,
        "Beginner_Note": beginner_note,
        "Trade_Quality": trade_quality
    }


# ────────────────────────────────────────────────────────────────
# SCREENING ENGINE
# ────────────────────────────────────────────────────────────────

# ════════════════════════════════════════════════════════════════
# EW STATE META — Duration / Next-State / Transition helpers
# ════════════════════════════════════════════════════════════════
_STATE_DURATION_BARS = {
    # Long (weekly bars)
    "CAPITULATION — BULL CYCLE STARTING":  (4,  16),
    "ACCUMULATION — DOW PHASE 1":          (8,  26),
    "WAVE 2 BUY ZONE — BEST LONG ENTRY":   (4,  13),
    "WAVE 3 — STRONGEST WAVE (RIDE IT)":   (13, 52),
    "WAVE 5 — LATE BULL, START TRIMMING":  (4,  13),
    "BLOWOFF TOP — EXIT ALL LONGS":        (1,   4),
    "BEAR MARKET — AVOID / CASH":          (13, 78),
    "B-WAVE BULL TRAP — FAKE RALLY":       (2,   8),
    "TRANSITIONING / SIDEWAYS":            (4,  26),
    # Mid (daily bars)
    "WAVE 2 BUY ZONE (BEST RISK:REWARD)":  (5,  21),
    "WAVE 3 STARTING — ENTER NOW":         (3,   8),
    "WAVE 3 ACTIVE — HOLD / TRAIL":        (10, 40),
    "WAVE 3 ACTIVE":                       (10, 40),
    "TRIANGLE — WAIT FOR THRUST":          (5,  20),
    "WAVE 5 — REDUCE RISK":                (5,  15),
    "B-WAVE TRAP — STAND ASIDE":           (3,  10),
    "ACCUMULATION — BUILD SLOWLY":         (10, 30),
    "WATCH LIST — SETUP FORMING":          (3,  15),
    # Short (daily bars)
    "3RD OF 3RD WAVE — DO NOT SHORT":      (2,   6),
    "WAVE 3 BREAKOUT — ENTER NOW":         (2,   6),
    "TRIANGLE THRUST — BUY BREAKOUT":      (2,   8),
    "WAVE 3 ACTIVE — RIDE IT":             (5,  20),
    "WAVE 5 TOP — START EXITING":          (3,  10),
    "BLOWOFF — EXIT IMMEDIATELY":          (1,   3),
    "SETUP FORMING — WAIT FOR SIGNAL":     (3,  10),
}

_NEXT_STATE_MAP = {
    # Long
    "CAPITULATION — BULL CYCLE STARTING":  ("ACCUMULATION — DOW PHASE 1",          6,  13),
    "ACCUMULATION — DOW PHASE 1":          ("WAVE 2 BUY ZONE — BEST LONG ENTRY",   4,  10),
    "WAVE 2 BUY ZONE — BEST LONG ENTRY":   ("WAVE 3 — STRONGEST WAVE (RIDE IT)",   2,   8),
    "WAVE 3 — STRONGEST WAVE (RIDE IT)":   ("WAVE 5 — LATE BULL, START TRIMMING", 13,  52),
    "WAVE 5 — LATE BULL, START TRIMMING":  ("BLOWOFF TOP — EXIT ALL LONGS",        2,   8),
    "BLOWOFF TOP — EXIT ALL LONGS":        ("BEAR MARKET — AVOID / CASH",          1,   3),
    "BEAR MARKET — AVOID / CASH":          ("CAPITULATION — BULL CYCLE STARTING", 13,  52),
    "B-WAVE BULL TRAP — FAKE RALLY":       ("BEAR MARKET — AVOID / CASH",          2,   8),
    "TRANSITIONING / SIDEWAYS":            ("WAVE 2 BUY ZONE — BEST LONG ENTRY",  4,  13),
    # Mid
    "WAVE 2 BUY ZONE (BEST RISK:REWARD)":  ("WAVE 3 STARTING — ENTER NOW",        3,   8),
    "WAVE 3 STARTING — ENTER NOW":         ("WAVE 3 ACTIVE — HOLD / TRAIL",       1,   3),
    "WAVE 3 ACTIVE — HOLD / TRAIL":        ("WAVE 5 — REDUCE RISK",              10,  40),
    "WAVE 3 ACTIVE":                       ("WAVE 5 — REDUCE RISK",              10,  40),
    "TRIANGLE — WAIT FOR THRUST":          ("WAVE 3 ACTIVE — HOLD / TRAIL",       2,   6),
    "WAVE 5 — REDUCE RISK":                ("B-WAVE TRAP — STAND ASIDE",          5,  15),
    "B-WAVE TRAP — STAND ASIDE":           ("ACCUMULATION — BUILD SLOWLY",        3,  10),
    "ACCUMULATION — BUILD SLOWLY":         ("WAVE 2 BUY ZONE (BEST RISK:REWARD)", 5,  15),
    "WATCH LIST — SETUP FORMING":          ("WAVE 2 BUY ZONE (BEST RISK:REWARD)", 3,  10),
    # Short
    "3RD OF 3RD WAVE — DO NOT SHORT":      ("WAVE 5 TOP — START EXITING",         2,   6),
    "WAVE 3 BREAKOUT — ENTER NOW":         ("WAVE 3 ACTIVE — RIDE IT",            1,   3),
    "TRIANGLE THRUST — BUY BREAKOUT":      ("WAVE 3 ACTIVE — RIDE IT",            1,   3),
    "WAVE 3 ACTIVE — RIDE IT":             ("WAVE 5 TOP — START EXITING",         5,  20),
    "WAVE 5 TOP — START EXITING":          ("BLOWOFF — EXIT IMMEDIATELY",         2,   8),
    "BLOWOFF — EXIT IMMEDIATELY":          ("SETUP FORMING — WAIT FOR SIGNAL",    1,   3),
    "SETUP FORMING — WAIT FOR SIGNAL":     ("WAVE 3 BREAKOUT — ENTER NOW",        3,  10),
}

_TRANSITION_TRIGGER_MAP = {
    # Long
    "CAPITULATION — BULL CYCLE STARTING":  "OBV turns up + RSI > 35 + 2 higher-low weekly closes",
    "ACCUMULATION — DOW PHASE 1":          "Price reclaims 50 EMA with expanding volume",
    "WAVE 2 BUY ZONE — BEST LONG ENTRY":   "Bounce from 61.8% Fib with MACD cross-up",
    "WAVE 3 — STRONGEST WAVE (RIDE IT)":   "All 3 MAs bull-aligned + MACD histogram expanding",
    "WAVE 5 — LATE BULL, START TRIMMING":  "RSI > 70 divergence + OBV bear-div forming",
    "BLOWOFF TOP — EXIT ALL LONGS":        "Volume climax candle + RSI > 80 reversal",
    "BEAR MARKET — AVOID / CASH":          "Price reclaims 200 EMA + MACD cross-up above zero",
    "B-WAVE BULL TRAP — FAKE RALLY":       "MACD cross-down + price breaks back below 200 EMA",
    "TRANSITIONING / SIDEWAYS":            "MACD cross-up or 61.8% Fib bounce with volume",
    # Mid
    "WAVE 2 BUY ZONE (BEST RISK:REWARD)":  "MACD cross-up + price holds 61.8% Fib level",
    "WAVE 3 STARTING — ENTER NOW":         "Price + volume break above recent swing high",
    "WAVE 3 ACTIVE — HOLD / TRAIL":        "Price pulls back to 20 EMA without MACD cross-down",
    "WAVE 3 ACTIVE":                       "Price pulls back to 20 EMA without MACD cross-down",
    "TRIANGLE — WAIT FOR THRUST":          "Volume surge + close above triangle upper boundary",
    "WAVE 5 — REDUCE RISK":                "OBV bear-div + RSI > 65 with MACD histogram shrinking",
    "B-WAVE TRAP — STAND ASIDE":           "Break of most recent swing low on volume",
    "ACCUMULATION — BUILD SLOWLY":         "Price reclaims 50 EMA + OBV trending up",
    "WATCH LIST — SETUP FORMING":          "MACD cross-up + RSI > 50 + price > 20 EMA",
    # Short
    "3RD OF 3RD WAVE — DO NOT SHORT":      "Volume dries up + RSI > 75 divergence",
    "WAVE 3 BREAKOUT — ENTER NOW":         "Sustained close + volume above breakout level",
    "TRIANGLE THRUST — BUY BREAKOUT":      "Second close above triangle boundary on volume",
    "WAVE 3 ACTIVE — RIDE IT":             "20 EMA acts as support + hold while RSI > 50",
    "WAVE 5 TOP — START EXITING":          "Volume spike + bearish engulfing daily candle",
    "BLOWOFF — EXIT IMMEDIATELY":          "Any close below 20 EMA with volume > 1.5x average",
    "SETUP FORMING — WAIT FOR SIGNAL":     "MACD cross-up + RSI > 50 + price > 50 EMA",
}


def _bars_to_human(bars_min, bars_max, horizon):
    """Convert a bar-count range to a readable human string."""
    if horizon == "long":  # weekly bars
        wk_lo, wk_hi = bars_min, bars_max
        if wk_hi <= 4:
            return f"~{wk_lo}-{wk_hi} weeks"
        mo_lo = round(wk_lo / 4.3, 1)
        mo_hi = round(wk_hi / 4.3, 1)
        if mo_hi <= 3:
            return f"~{mo_lo}-{mo_hi} months"
        return f"~{round(mo_lo)}-{round(mo_hi)} months"
    else:  # daily bars (mid + short)
        if bars_max <= 10:
            return f"~{bars_min}-{bars_max} days"
        wk_lo = round(bars_min / 5, 1)
        wk_hi = round(bars_max / 5, 1)
        if wk_hi <= 8:
            return f"~{wk_lo}-{wk_hi} weeks"
        mo_lo = round(wk_lo / 4.3, 1)
        mo_hi = round(wk_hi / 4.3, 1)
        return f"~{mo_lo}-{mo_hi} months"


def _current_state_bars(df, state_key, horizon):
    """Count consecutive bars the stock has been in the current EW state."""
    if df is None or len(df) < 5:
        return 0
    c = df["Close"].values
    n = len(c)
    p200 = min(200, max(20, n // 2))
    p50  = min(50,  max(10, n // 3))
    m200 = pd.Series(c).ewm(span=p200, adjust=False).mean().values
    m50  = pd.Series(c).ewm(span=p50,  adjust=False).mean().values
    s = state_key.upper()
    if "WAVE 3" in s or "3RD OF 3RD" in s or "BREAKOUT" in s:
        cond = lambda i: c[i] > m200[i] and c[i] > m50[i]
    elif "WAVE 2" in s or "BUY ZONE" in s:
        cond = lambda i: c[i] > m200[i]
    elif "CAPITULATION" in s or "ACCUMULATION" in s:
        cond = lambda i: c[i] <= m200[i]
    elif "BEAR" in s or "BLOWOFF" in s or "TRAP" in s:
        cond = lambda i: c[i] < m200[i]
    else:
        cond = lambda i: True
    count = 0
    for i in range(n - 1, max(n - 200, 0), -1):
        if cond(i):
            count += 1
        else:
            break
    return count



# ════════════════════════════════════════════════════════════════
# FROST & PRECHTER — COMPLETE RULE SET ADDITIONS
# ════════════════════════════════════════════════════════════════

# ────────────────────────────────────────────────────────────────
# A1. WAVE DEGREE CLASSIFIER
#     Supercycle / Cycle / Primary / Intermediate / Minor / Minute
# ────────────────────────────────────────────────────────────────
def classify_wave_degree(horizon, n_bars, bar_interval="1wk"):
    """
    Assigns Frost & Prechter wave degree based on timeframe + bar count.
    Grand Supercycle → years/decades (beyond our data)
    Supercycle       → weekly 5yr
    Cycle            → weekly 1-2yr
    Primary          → daily 6-12mo
    Intermediate     → daily 1-3mo
    Minor            → daily 2-6wk
    Minute           → daily <2wk
    """
    if bar_interval == "1wk":
        if n_bars >= 200:
            return "Supercycle"
        elif n_bars >= 80:
            return "Cycle"
        else:
            return "Primary"
    else:  # daily
        if n_bars >= 180:
            return "Primary"
        elif n_bars >= 60:
            return "Intermediate"
        elif n_bars >= 20:
            return "Minor"
        else:
            return "Minute"


# ────────────────────────────────────────────────────────────────
# A2. CORRECTIVE PATTERN CLASSIFIER
#     Zigzag (5-3-5) | Flat (3-3-5) | Triangle (3-3-3-3-3)
#     Double Three | Irregular
# ────────────────────────────────────────────────────────────────
def classify_corrective_pattern(pivots_df, close_arr, swg_hi, swg_lo):
    """
    Uses confirmed pivots to classify the most recent corrective structure.
    Returns a string: Zigzag / Flat / Triangle / Double-Three / Unknown
    """
    if pivots_df is None or pivots_df.empty or len(close_arr) < 20:
        return "Unknown"

    lows_  = pivots_df[pivots_df["PivotType"] == "LOW"].sort_values("PivotBar")
    highs_ = pivots_df[pivots_df["PivotType"] == "HIGH"].sort_values("PivotBar")

    if len(lows_) < 2 or len(highs_) < 1:
        return "Unknown"

    # Most recent A-low and B-high
    last_low_a  = lows_.iloc[-1]["PivotPrice"]
    last_low_b  = lows_.iloc[-2]["PivotPrice"] if len(lows_) >= 2 else None
    last_high_b = highs_.iloc[-1]["PivotPrice"]
    cur         = close_arr[-1]
    fib_range   = swg_hi - swg_lo if swg_hi > swg_lo else 0.001

    # Zigzag: Wave B retraces < 61.8% of Wave A
    if last_low_b is not None:
        wave_a = abs(swg_hi - last_low_a)
        wave_b = abs(last_high_b - last_low_a)
        b_retrace = wave_b / wave_a if wave_a > 0 else 0

        if b_retrace < 0.618:
            return "Zigzag (5-3-5)"
        elif 0.80 <= b_retrace <= 1.02:
            return "Flat (3-3-5)"
        elif b_retrace > 1.02:
            return "Expanded Flat / Irregular"

    # Triangle: range contracting in last 5 pivots
    all_pivots = pivots_df.sort_values("PivotBar").tail(10)
    if len(all_pivots) >= 6:
        prices = all_pivots["PivotPrice"].values
        highs_seq = prices[1::2]
        lows_seq  = prices[::2]
        if len(highs_seq) >= 2 and len(lows_seq) >= 2:
            h_contracting = highs_seq[-1] < highs_seq[-2] if len(highs_seq) >= 2 else False
            l_contracting = lows_seq[-1]  > lows_seq[-2]  if len(lows_seq)  >= 2 else False
            if h_contracting and l_contracting:
                return "Triangle (3-3-3-3-3)"

    return "Simple Correction / Double-Three"


# ────────────────────────────────────────────────────────────────
# A3. DIAGONAL TRIANGLE DETECTOR (Frost Ch 1-2)
#     Ending Diagonal = Wave 5 or Wave C converging wedge
#     Leading Diagonal = Wave 1 or Wave A converging wedge
# ────────────────────────────────────────────────────────────────
def detect_diagonal_triangle(df, horizon="short"):
    """
    Detects wedge / diagonal triangle pattern using recent 20-40 bars.
    Returns: 'Ending Diagonal', 'Leading Diagonal', or None
    """
    if df is None or len(df) < 20:
        return None

    n = min(40, len(df))
    highs  = df["High"].values[-n:]
    lows   = df["Low"].values[-n:]
    closes = df["Close"].values[-n:]

    # Fit linear trend to highs and lows
    x = np.arange(n)
    # Slope of upper boundary (highs)
    hi_slope = np.polyfit(x, highs, 1)[0]
    # Slope of lower boundary (lows)
    lo_slope = np.polyfit(x, lows, 1)[0]

    # Converging wedge: upper slope falling, lower slope rising (or both narrowing)
    converging = hi_slope < 0 and lo_slope > 0
    narrowing  = abs(highs[-1] - lows[-1]) < abs(highs[0] - lows[0]) * 0.75

    if not (converging or narrowing):
        return None

    # Ending diagonal: appears at end of Wave 5 (price near 52w high, RSI diverging)
    rsi = rsi_calc(closes)
    rsi_diverging = len(rsi) > 10 and closes[-1] > closes[-10] and rsi[-1] < rsi[-10]
    if rsi_diverging:
        return "Ending Diagonal (Wave 5 warning)"

    # Leading diagonal: appears at start (price recovering from lows)
    price_recovering = closes[-1] > closes[0]
    if price_recovering and not rsi_diverging:
        return "Leading Diagonal (Wave 1 / Wave A)"

    return "Diagonal Triangle (Unspecified)"


# ────────────────────────────────────────────────────────────────
# A4. TREND CHANNEL BUILDER (Frost Ch 2 — Channeling)
#     Connects W2 low → W4 low (base channel)
#     Projects W5 target from W3 top (parallel)
# ────────────────────────────────────────────────────────────────
def build_wave_channel(pivots_df, df):
    """
    Frost & Prechter channeling technique:
    1) Draw line through W2 and W4 bottoms
    2) Parallel through W3 top → gives W5 target zone
    Returns dict with channel values or empty dict.
    """
    if pivots_df is None or pivots_df.empty or df is None or len(df) < 20:
        return {"Channel_Base": "", "Channel_Top": "", "W5_Channel_Target": ""}

    lows  = pivots_df[pivots_df["PivotType"] == "LOW"].sort_values("PivotBar")
    highs = pivots_df[pivots_df["PivotType"] == "HIGH"].sort_values("PivotBar")

    if len(lows) < 2 or len(highs) < 1:
        return {"Channel_Base": "", "Channel_Top": "", "W5_Channel_Target": ""}

    # Use most recent confirmed pivot low pair as W2 / W4 proxies
    w4_low_price  = float(lows.iloc[-1]["PivotPrice"])
    w2_low_price  = float(lows.iloc[-2]["PivotPrice"]) if len(lows) >= 2 else w4_low_price
    w3_high_price = float(highs.iloc[-1]["PivotPrice"])

    w4_low_bar = int(lows.iloc[-1]["PivotBar"])
    w2_low_bar = int(lows.iloc[-2]["PivotBar"]) if len(lows) >= 2 else w4_low_bar - 10

    # Slope of base channel
    bar_diff = w4_low_bar - w2_low_bar
    if bar_diff == 0:
        return {"Channel_Base": "", "Channel_Top": "", "W5_Channel_Target": ""}

    slope = (w4_low_price - w2_low_price) / bar_diff

    # Project forward ~5-15 bars for W5 channel target
    bars_forward = max(5, bar_diff // 2)
    n_total = len(df)
    w5_bar = n_total + bars_forward

    # Base channel at W5 bar
    channel_base_w5 = w4_low_price + slope * bars_forward

    # Height = W3 top minus W2 low (channel width)
    channel_width = w3_high_price - w2_low_price
    channel_top_w5 = channel_base_w5 + channel_width

    return {
        "Channel_Base": round(channel_base_w5, 2),
        "Channel_Top":  round(channel_top_w5,  2),
        "W5_Channel_Target": round(channel_top_w5, 2),
    }


# ────────────────────────────────────────────────────────────────
# A5. FIBONACCI TIME PROJECTIONS (Frost Ch 4)
#     Projects WHEN the next wave might end
#     Uses Fib ratios: 0.382, 0.618, 1.0, 1.618 of prior wave duration
# ────────────────────────────────────────────────────────────────
def fibonacci_time_projection(pivots_df, df, horizon="long"):
    """
    Projects the end date/bar of the CURRENT wave using Fibonacci time ratios
    applied to the immediately prior wave's duration.
    Returns estimated bars_remaining and calendar date.
    """
    result = {
        "Wave_Duration_Bars":    "",
        "Wave_End_Est_Bars":     "",
        "Wave_End_Est_Date":     "",
        "Wave_End_Est_Price":    "",
        "Next_Wave_Start_Est":   "",
        "Fib_Time_Ratio_Used":   "",
    }

    if pivots_df is None or pivots_df.empty or df is None or len(df) < 20:
        return result

    all_pivots = pivots_df.sort_values("ConfirmBar")
    if len(all_pivots) < 3:
        return result

    # Get last 3 confirmed pivots to measure wave durations
    p3 = all_pivots.iloc[-1]
    p2 = all_pivots.iloc[-2]
    p1 = all_pivots.iloc[-3]

    prior_wave_bars  = int(p2["ConfirmBar"]) - int(p1["ConfirmBar"])
    current_wave_bars = int(len(df) - 1) - int(p2["ConfirmBar"])

    if prior_wave_bars <= 0:
        return result

    # Fibonacci time ratios from Frost & Prechter Ch 4
    fib_ratios = [0.382, 0.618, 1.0, 1.618, 2.618]
    best_ratio = None
    bars_remaining = None

    for ratio in fib_ratios:
        projected_total = prior_wave_bars * ratio
        remaining = projected_total - current_wave_bars
        if remaining > 0:
            best_ratio = ratio
            bars_remaining = int(remaining)
            break

    if bars_remaining is None or bars_remaining > 200:
        bars_remaining = prior_wave_bars  # fallback: same duration as prior wave

    # Convert bars to calendar date
    try:
        last_date = pd.to_datetime(df.index[-1])
        if horizon == "long":
            end_date = last_date + pd.tseries.offsets.Week(bars_remaining)
            next_wave_date = last_date + pd.tseries.offsets.Week(bars_remaining + 2)
        else:
            end_date = last_date + pd.tseries.offsets.BDay(bars_remaining)
            next_wave_date = last_date + pd.tseries.offsets.BDay(bars_remaining + 3)

        # Estimate price at wave end using linear channel slope
        close_arr = df["Close"].values
        slope_30 = (close_arr[-1] - close_arr[-min(30, len(close_arr))]) / min(30, len(close_arr))
        est_price = close_arr[-1] + slope_30 * bars_remaining * 0.5  # damped projection

        result["Wave_Duration_Bars"]  = current_wave_bars
        result["Wave_End_Est_Bars"]   = bars_remaining
        result["Wave_End_Est_Date"]   = str(end_date.date())
        result["Wave_End_Est_Price"]  = round(float(est_price), 2)
        result["Next_Wave_Start_Est"] = str(next_wave_date.date())
        result["Fib_Time_Ratio_Used"] = str(best_ratio) if best_ratio else "1.0"

    except Exception:
        pass

    return result


# ────────────────────────────────────────────────────────────────
# A6. WALK-FORWARD BACKTEST ENGINE
#     Slides a window back in time, runs ew_screen(), records
#     signal → outcome (did price go up 5%+ in next N bars?)
# ────────────────────────────────────────────────────────────────
def backtest_ticker(ticker, horizon="long", lookback_windows=8, fwd_bars=20):
    """
    Walk-forward backtest for a single ticker.
    Returns DataFrame of: Date | State | Signal | Fwd_Return | Hit
    """
    days   = 365 * 5 if horizon == "long" else 365
    intv   = "1wk"   if horizon == "long" else "1d"
    df_all = download_data(ticker, days, interval=intv)

    if df_all is None or len(df_all) < 100:
        return pd.DataFrame()

    rows = []
    step = max(5, len(df_all) // (lookback_windows + 1))

    for i in range(lookback_windows):
        end_idx = len(df_all) - fwd_bars - i * step
        if end_idx < 60:
            break

        df_slice = df_all.iloc[:end_idx].copy()
        result   = ew_screen(df_slice, horizon)

        if result is None:
            continue

        state  = result["Elliott_State"]
        action = result["Recommended_Action"]
        price_at_signal = df_all["Close"].iloc[end_idx - 1]
        price_fwd = df_all["Close"].iloc[min(end_idx + fwd_bars - 1, len(df_all) - 1)]
        fwd_ret   = (price_fwd - price_at_signal) / price_at_signal * 100

        is_buy = any(k in state.upper() for k in ["WAVE 2", "WAVE 3", "ACCUMULATION", "CAPITULATION", "BREAKOUT"])
        hit    = (fwd_ret > 5.0) if is_buy else (fwd_ret < -2.0)

        rows.append({
            "Date":        str(df_all.index[end_idx - 1].date()),
            "Elliott_State": state,
            "Signal":      action,
            "Price":       round(float(price_at_signal), 2),
            "Fwd_Return_%": round(fwd_ret, 2),
            "Hit":         "✅" if hit else "❌",
            "Is_Buy_Signal": is_buy,
        })

    return pd.DataFrame(rows)


def run_backtest_summary(tickers, horizon="long", lookback_windows=6, fwd_bars=20):
    """
    Runs backtest across all tickers and returns summary DataFrame.
    """
    all_rows = []
    for ticker in tickers:
        try:
            bt = backtest_ticker(ticker, horizon, lookback_windows, fwd_bars)
            if not bt.empty:
                bt.insert(0, "Ticker", ticker)
                all_rows.append(bt)
        except Exception:
            pass

    if not all_rows:
        return pd.DataFrame()

    combined = pd.concat(all_rows, ignore_index=True)
    return combined



def ew_state_meta(state, df, horizon):
    """Return the 6 new EW state columns for a given state + dataframe."""
    key = str(state).strip().upper()
    dur_bars = _current_state_bars(df, key, horizon)
    dur_min, dur_max = _STATE_DURATION_BARS.get(key, (max(dur_bars, 1), max(dur_bars, 1)))
    dur_human = _bars_to_human(dur_min, dur_max, horizon) if dur_bars > 0 else "unknown"
    next_info = _NEXT_STATE_MAP.get(key)
    if next_info:
        next_state, eta_min, eta_max = next_info
        eta_human = _bars_to_human(eta_min, eta_max, horizon)
        eta_bars_display = f"{eta_min}-{eta_max}"
    else:
        next_state, eta_bars_display, eta_human = "—", "—", "—"
    trigger = _TRANSITION_TRIGGER_MAP.get(key, "Watch RSI + MACD + price vs EMAs")
    return {
        "State_Duration_Bars":  dur_bars if dur_bars > 0 else "—",
        "State_Duration_Human": dur_human,
        "Next_EW_State":        next_state,
        "Next_State_ETA_Bars":  eta_bars_display,
        "Next_State_ETA_Human": eta_human,
        "Transition_Trigger":   trigger,
    }

def ew_screen(df, horizon="long"):
    if df is None or len(df) < 50:
        return None

    c = df["Close"].values
    h = df["High"].values
    l = df["Low"].values
    v = df["Volume"].values
    n = len(c)

    p200 = min(200, max(20, n // 2))
    p50 = min(50, max(10, n // 3))
    p20 = 20 if n >= 20 else max(5, n // 4)

    m200 = ema(c, p200)
    m50 = ema(c, p50)
    m20 = ema(c, p20)

    above_200 = c[-1] > m200[-1]
    above_50 = c[-1] > m50[-1]
    above_20 = c[-1] > m20[-1]

    bull_ma_score = int(above_200) + int(above_50) + int(above_20)
    ma_bull_align = m200[-1] < m50[-1] < m20[-1] < c[-1]
    ma_bear_align = m200[-1] > m50[-1] > m20[-1] > c[-1]

    rsi_arr = rsi_calc(c)
    if len(rsi_arr) == 0:
        return None

    rsi_cur = rsi_arr[-1]
    rsi_prev = rsi_arr[-5] if len(rsi_arr) > 5 else rsi_cur
    rsi_rising = rsi_cur > rsi_prev

    macd_line, macd_signal, macd_hist = macd_calc(c)
    macd_bull = macd_line[-1] > macd_signal[-1] and macd_line[-1] > 0
    macd_bear = macd_line[-1] < macd_signal[-1] and macd_line[-1] < 0
    macd_expanding = len(macd_hist) > 3 and macd_hist[-1] > macd_hist[-2] > macd_hist[-3]
    macd_shrinking = len(macd_hist) > 3 and macd_hist[-1] < macd_hist[-2] < macd_hist[-3]
    macd_div_bull = macd_line[-1] > macd_signal[-1] and macd_line[-1] < 0
    macd_div_bear = macd_line[-1] < macd_signal[-1] and macd_line[-1] > 0
    macd_cross_up = len(macd_line) > 2 and macd_line[-1] > macd_signal[-1] and macd_line[-2] <= macd_signal[-2]

    vol_ma20 = pd.Series(v).rolling(20).mean().values
    vol_ratio = v[-1] / (vol_ma20[-1] + 1e-6) if len(vol_ma20) else 0
    vol_rising = np.mean(v[-5:]) > np.mean(v[-20:]) if len(v) >= 20 else False
    vol_dry = vol_ratio < 0.75
    vol_surge = vol_ratio > 1.1   # Wave 3 = sustained volume, not just spikes
    vol_climax = vol_ratio > 2.5

    obv = obv_calc(c, v)
    obv_ma = pd.Series(obv).rolling(20).mean().values
    obv_rising = obv[-1] > obv_ma[-1] and obv[-1] > obv[-5] if len(obv) > 20 and len(obv_ma) > 0 else False
    obv_bull_div = c[-1] < c[-10] and obv[-1] > obv[-10] if len(c) > 10 else False
    obv_bear_div = c[-1] > c[-10] and obv[-1] < obv[-10] if len(c) > 10 else False

    lb = min(260, n) if horizon == "long" else min(100, n)  # long=~5yr weekly, mid/short=100 daily
    swg_hi = np.max(h[-lb:])
    swg_lo = np.min(l[-lb:])
    fib_range = swg_hi - swg_lo if swg_hi > swg_lo else 0.0001

    f382 = swg_hi - fib_range * 0.382
    f500 = swg_hi - fib_range * 0.500
    f618 = swg_hi - fib_range * 0.618
    f786 = swg_hi - fib_range * 0.786
    f100 = swg_lo
    f161 = swg_hi + fib_range * 0.618

    in_w2_zone = False  # defined after rule1_ok below
    near_bottom = c[-1] <= f100 * 1.05 and not above_50

    hi52 = np.max(h[-252:]) if n >= 252 else np.max(h)
    lo52 = np.min(l[-252:]) if n >= 252 else np.min(l)
    pct_from_hi = (hi52 - c[-1]) / hi52 * 100 if hi52 != 0 else 0
    pct_from_lo = (c[-1] - lo52) / lo52 * 100 if lo52 != 0 else 0

    range10 = (np.max(h[-10:]) - np.min(l[-10:])) if n >= 10 else 0
    range20 = (np.max(h[-20:]) - np.min(l[-20:])) if n >= 20 else 0
    range40 = (np.max(h[-40:]) - np.min(l[-40:])) if n >= 40 else 0
    range_contracting = range20 > 0 and range40 > 0 and range10 < range20 * 0.7 and range20 < range40 * 0.7

    selling_climax = vol_climax and not above_50 and rsi_cur < 30
    blowoff = vol_climax and above_200 and rsi_cur > 75
    wave3_active = macd_bull and macd_expanding and bull_ma_score >= 2 and (vol_surge or vol_ratio > 0.9)
    wave5_warn = (
        c[-1] >= np.max(c[-20:]) * 0.995 and
        vol_dry and
        (rsi_cur > 65 or obv_bear_div) and
        above_200
        # macd_div_bear removed: Wave 5 top warning must fire BEFORE MACD rolls over
    )
    b_trap = ((not above_200) and len(c) > 5 and c[-1] > c[-5] and macd_shrinking and vol_ratio < 1.1)
    accumulation = above_50 and not above_200 and 35 < rsi_cur < 58 and (obv_rising or rsi_rising)  # EW-V3 fix: early Dow Phase1 OBV may lag

    rule1_ok = c[-1] > f100
    in_w2_zone = (f618 * 0.97 <= c[-1] <= f618 * 1.03) and rule1_ok  # EW-V2 fix: rule1_ok guards Wave2, not above_200
    w4_overlap_risk = above_200 and c[-1] < f786 and 35 < rsi_cur < 50

    pivot_info = recent_pivot_summary(
        df,
        left_bars=PIVOT_LEFT_BARS,
        right_bars=PIVOT_RIGHT_BARS,
        near_bars=PIVOT_NEAR_BARS
    )

    score = 0
    signals = []

    if horizon == "long":
        if selling_climax:
            score += 20; signals.append("Selling Climax")
        if near_bottom:
            score += 15; signals.append("Near Cycle Bottom")
        if obv_bull_div:
            score += 15; signals.append("OBV Bullish Divergence")
        if macd_div_bull:
            score += 10; signals.append("MACD Below-Zero Bull Cross")
        if ma_bull_align:
            score += 10; signals.append("All MAs Bull Aligned")
        if bull_ma_score >= 2:
            score += 10; signals.append(f"Dow Score {bull_ma_score}/3")
        if rsi_cur < 40 and rsi_rising:
            score += 10; signals.append("RSI Recovering from Oversold")
        if pct_from_lo < 25:
            score += 5; signals.append("Near 52-Week Low")
        if above_200:
            score += 5; signals.append("Above 200 EMA")

        if selling_climax and obv_bull_div:
            state = "CAPITULATION — Bull Cycle Starting"
        elif accumulation or (near_bottom and obv_rising):
            state = "ACCUMULATION — Dow Phase 1"
        elif (ma_bull_align or bull_ma_score == 3) and macd_bull and macd_expanding:
            state = "WAVE 3 — Strongest Wave (Ride It)"  # EW-V4 fix: catch early W3 when 50EMA still below 200EMA
        elif bull_ma_score >= 2 and (macd_div_bull or in_w2_zone):
            state = "WAVE 2 Buy Zone — Best Long Entry"
        elif wave5_warn:
            state = "WAVE 5 — Late Bull, Start Trimming"
        elif blowoff:
            state = "BLOWOFF TOP — Exit All Longs"
        elif ma_bear_align or (not above_200 and not above_50 and rsi_cur < 45):
            state = "BEAR MARKET — Avoid / Cash"  # EW-V5 fix: partial bear (dead-cat bounce won't fool it)
        elif b_trap:
            state = "B-WAVE BULL TRAP — Fake Rally"
        else:
            state = "TRANSITIONING / Sideways"

        action = (
            "BUY / BUILD POSITION" if any(x in state for x in ["CAPITULATION", "ACCUMULATION", "WAVE 2"])
            else "HOLD / ADD DIPS" if "WAVE 3" in state
            else "TRIM / EXIT" if any(x in state for x in ["WAVE 5", "BLOWOFF", "BEAR", "TRAP"])
            else "WATCH"
        )
        hold_period = "1-5 Years"
        risk = f"Stop: 200 EMA ({fmt_price(m200[-1])}) | Wave2 invalidation: {fmt_price(f100)}"

    elif horizon == "mid":
        if in_w2_zone:
            score += 20; signals.append("In Wave 2 61.8% Zone")
        if obv_bull_div:
            score += 15; signals.append("OBV Bullish Divergence")
        if macd_div_bull or macd_cross_up:
            score += 15; signals.append("MACD Bullish Cross")
        if bull_ma_score >= 2:
            score += 10; signals.append(f"Dow Score {bull_ma_score}/3")
        if 40 <= rsi_cur <= 60 and rsi_rising:
            score += 10; signals.append("RSI Neutral Rising")
        if vol_rising:
            score += 10; signals.append("Volume Expanding")
        if above_50 and not above_200:
            score += 10; signals.append("Reclaiming 50 EMA")
        if range_contracting:
            score += 5; signals.append("Triangle Compression")
        if pct_from_hi < 30 and above_200:
            score += 5; signals.append("Near High in Bull Trend")

        if in_w2_zone and obv_bull_div:
            state = "WAVE 2 Buy Zone (Best Risk:Reward)"
        elif macd_cross_up and above_50 and vol_rising:
            state = "WAVE 3 Starting — Enter Now"
        elif wave3_active:
            state = "WAVE 3 Active — Hold / Trail"
        elif range_contracting and above_50:
            state = "TRIANGLE — Wait for Thrust"
        elif macd_bull and ma_bull_align:
            state = "WAVE 3 Active"
        elif wave5_warn:
            state = "WAVE 5 — Reduce Risk"
        elif b_trap:
            state = "B-WAVE TRAP — Stand Aside"
        elif accumulation:
            state = "ACCUMULATION — Build Slowly"
        else:
            state = "WATCH LIST — Setup Forming"

        action = (
            "BUY HERE" if "WAVE 2" in state
            else "ENTER LONG" if "Starting" in state
            else "HOLD" if "WAVE 3 Active" in state or "Hold" in state
            else "BUY ON BREAKOUT" if "TRIANGLE" in state
            else "REDUCE / EXIT" if any(x in state for x in ["WAVE 5", "TRAP"])
            else "WATCH"
        )
        hold_period = "2 Weeks - 4 Months"
        risk = f"Stop: 61.8% Fib ({fmt_price(f618)}) | 50 EMA ({fmt_price(m50[-1])})"

    else:
        if macd_bull and macd_expanding:
            score += 25; signals.append("MACD Bull + Expanding")
        if bull_ma_score == 3:
            score += 20; signals.append("All 3 MAs Bullish")
        if vol_ratio > 1.5:
            score += 15; signals.append(f"Volume Surge {round(vol_ratio,1)}x")
        if 55 <= rsi_cur <= 75:
            score += 10; signals.append("RSI Bullish Momentum")
        if obv_rising:
            score += 10; signals.append("OBV Rising")
        if macd_cross_up:
            score += 10; signals.append("Fresh MACD Bull Cross")
        if above_20 and above_50:
            score += 5; signals.append("Price Above 20 & 50 EMA")
        if vol_ratio > 2.0:
            score += 5; signals.append("Volume Climax Confirmation")

        if macd_bull and macd_expanding and bull_ma_score >= 2 and vol_surge:
            state = "3rd of 3rd Wave — DO NOT SHORT"
        elif macd_cross_up and vol_ratio > 1.3 and above_50:
            state = "WAVE 3 Breakout — Enter Now"
        elif range_contracting and macd_cross_up:
            state = "TRIANGLE THRUST — Buy Breakout"
        elif macd_bull and vol_rising and bull_ma_score >= 2:
            state = "WAVE 3 Active — Ride It"
        elif wave5_warn:
            state = "WAVE 5 TOP — Start Exiting"
        elif blowoff:
            state = "BLOWOFF — Exit Immediately"
        else:
            state = "SETUP FORMING — Wait for Signal"

        action = (
            "BUY NOW / LONG" if any(x in state for x in ["3rd of 3rd", "Breakout", "THRUST"])
            else "HOLD LONG" if "WAVE 3 Active" in state or "Ride It" in state
            else "EXIT / SHORT" if any(x in state for x in ["WAVE 5", "BLOWOFF"])
            else "WAIT"
        )
        hold_period = "Hours - 2 Weeks"
        risk = f"Trail: 20 EMA ({fmt_price(m20[-1])}) | Stop: 50 EMA ({fmt_price(m50[-1])})"

    explain = wave_guidance(
        state=state,
        close=c[-1],
        f382=f382,
        f500=f500,
        f618=f618,
        f786=f786,
        f100=f100,
        f161=f161,
        hi52=hi52,
        lo52=lo52,
        m20=m20[-1],
        m50=m50[-1],
        m200=m200[-1]
    )


    # ── Frost & Prechter: Channel + Fib Time (injected before return) ────
    _piv_df = detect_confirmed_pivots(df, PIVOT_LEFT_BARS, PIVOT_RIGHT_BARS)
    channel_info = build_wave_channel(_piv_df, df)
    fib_time     = fibonacci_time_projection(_piv_df, df, horizon)

    return {
        "EW_Score": min(score, 100),
        "Trade_Quality": explain["Trade_Quality"],
        "Elliott_State": state,
        "Current_Price": fmt_price(c[-1]),
        "Current_Wave_Target": explain["Current_Wave_Target"],
        "Ideal_Entry_Price": explain["Ideal_Entry_Price"],
        "Pullback_Buy_Zone": explain["Pullback_Buy_Zone"],
        "Stop_Loss": explain["Stop_Loss"],
        "Invalidation_Level": explain["Invalidation_Level"],
        "Extension_Target": explain["Extension_Target"],
        "If_Extended_Then": explain["If_Extended_Then"],
        "Beginner_Note": explain["Beginner_Note"],
        "RSI": round(float(rsi_cur), 1),
        "Vol_Ratio": round(float(vol_ratio), 2),
        "Dow_MA_Score": f"{bull_ma_score}/3",
        "OBV_Divergence": "YES" if obv_bull_div else "No",
        "MACD_Signal": "BULL" if macd_bull else "CROSS↑" if macd_cross_up else "BEAR" if macd_bear else "NEUTRAL",
        "Pct_from_52w_High": round(float(pct_from_hi), 1),
        "Pct_from_52w_Low": round(float(pct_from_lo), 1),
        "Key_Signals": ", ".join(signals) if signals else "None",
        "52w_High": fmt_price(hi52),
        "52w_Low": fmt_price(lo52),
        "Fib_61.8%": fmt_price(f618),
        "Fib_38.2%": fmt_price(f382),
        "Fib_161.8%_Target": fmt_price(f161),
        "Recommended_Action": action,
        "Hold_Period": hold_period,
        "Risk_Management": risk,
        "Rule1_Wave2_OK": "OK" if rule1_ok else "VIOLATED",
        "W4_Overlap_Risk": "YES" if w4_overlap_risk else "No",
        "Pivot_Low": pivot_info["Pivot_Low"],
        "Pivot_Low_Date": pivot_info["Pivot_Low_Date"],
        "Pivot_Low_Price": pivot_info["Pivot_Low_Price"],
        "Pivot_Low_Bars_Ago": pivot_info["Pivot_Low_Bars_Ago"],
        "Pivot_High": pivot_info["Pivot_High"],
        "Pivot_High_Date": pivot_info["Pivot_High_Date"],
        "Pivot_High_Price": pivot_info["Pivot_High_Price"],
        "Pivot_High_Bars_Ago": pivot_info["Pivot_High_Bars_Ago"],

        # ── NEW: Frost & Prechter Complete Rule Set ──────────────────────
        "Wave_Degree":          classify_wave_degree(horizon, n,
                                    "1wk" if horizon == "long" else "1d"),
        "Corrective_Pattern":   classify_corrective_pattern(
                                    detect_confirmed_pivots(df, PIVOT_LEFT_BARS, PIVOT_RIGHT_BARS),
                                    c, swg_hi, swg_lo),
        "Diagonal_Triangle":    detect_diagonal_triangle(df, horizon) or "None",
        "Channel_Base":         channel_info.get("Channel_Base", ""),
        "Channel_Top":          channel_info.get("Channel_Top", ""),
        "W5_Channel_Target":    channel_info.get("W5_Channel_Target", ""),
        "Wave_Duration_Bars":   fib_time.get("Wave_Duration_Bars", ""),
        "Wave_End_Est_Bars":    fib_time.get("Wave_End_Est_Bars", ""),
        "Wave_End_Est_Date":    fib_time.get("Wave_End_Est_Date", ""),
        "Wave_End_Est_Price":   fib_time.get("Wave_End_Est_Price", ""),
        "Next_Wave_Start_Est":  fib_time.get("Next_Wave_Start_Est", ""),
        "Fib_Time_Ratio":       fib_time.get("Fib_Time_Ratio_Used", ""),
                **ew_state_meta(state, df, horizon)
    }




# ════════════════════════════════════════════════════════════════
# U.S. EXCHANGE UNIVERSE BUILDERS
# ════════════════════════════════════════════════════════════════

# ── Public ETF Master List ───────────────────────────────────────
ETF_UNIVERSE = {
    # Broad Market
    "SPY": "S&P 500 ETF", "QQQ": "Nasdaq-100 ETF", "DIA": "Dow 30 ETF",
    "IWM": "Russell 2000 ETF", "VTI": "Total US Market ETF", "VT": "Total World ETF",
    # Sector SPDRs
    "XLK": "Technology", "XLF": "Financials", "XLV": "Health Care",
    "XLE": "Energy", "XLY": "Consumer Discret.", "XLP": "Consumer Staples",
    "XLI": "Industrials", "XLU": "Utilities", "XLB": "Materials",
    "XLRE": "Real Estate", "XLC": "Communication",
    # Thematic
    "SOXX": "Semiconductors", "SMH": "Semiconductors 2",
    "BOTZ": "Robotics & AI", "ROBO": "Robotics", "ARKK": "ARK Innovation",
    "ARKG": "ARK Genomics", "ARKW": "ARK Web 3.0",
    "BUG": "Cybersecurity", "CIBR": "Cybersecurity 2",
    "SKYY": "Cloud Computing", "WCLD": "Cloud 2", "FDN": "Internet",
    "GLD": "Gold", "SLV": "Silver", "USO": "Oil", "UNG": "Nat Gas",
    "TAN": "Solar", "FAN": "Wind", "ICLN": "Clean Energy", "URA": "Uranium",
    "LIT": "Lithium & Battery", "DBA": "Agriculture",
    "AGG": "Bonds Agg", "TLT": "20yr Treasury", "IEF": "7-10yr Treasury",
    "SHY": "1-3yr Treasury", "LQD": "IG Corp Bonds", "HYG": "High Yield",
    "BIL": "T-Bills", "BNDX": "Intl Bonds", "EMB": "EM Bonds",
    "ITA": "Defense & Aerospace", "PPA": "Defense 2", "DFEN": "Defense 3x",
    "FXI": "China Large Cap", "MCHI": "MSCI China",
    "EWG": "Germany", "EWJ": "Japan", "EWU": "UK", "INDA": "India",
    "EWW": "Mexico", "EWA": "Australia", "EWC": "Canada",
    "VNQ": "REIT", "IYR": "Real Estate 2",
    "GDX": "Gold Miners", "GDXJ": "Jr Gold Miners",
    "XOP": "Oil & Gas E&P", "OIH": "Oil Services",
    "IBB": "Biotech", "XBI": "Biotech 2",
    "KRE": "Regional Banks", "KBE": "Banks",
    "JETS": "Airlines", "AWAY": "Travel",
    "ARKX": "Space Exploration", "UFO": "Space",
}

def get_etf_universe():
    rows = [{"Ticker": k, "Company": v, "Sector": "ETF", "SubIndustry": "Public ETF"}
            for k, v in ETF_UNIVERSE.items()]
    return pd.DataFrame(rows)


def get_nyse_listed():
    """Fetch NYSE-listed common stocks from NASDAQ trader file."""
    url = "https://www.nasdaqtrader.com/dynamic/SymDir/otherlisted.txt"
    try:
        r = requests.get(url, headers=HEADERS, timeout=30)
        r.raise_for_status()
        lines = r.text.splitlines()
        rows = [line.split("|") for line in lines if "|" in line]
        if len(rows) < 2:
            return pd.DataFrame()
        df = pd.DataFrame(rows[1:], columns=rows[0])
        df = df[df.get("ACT Symbol", pd.Series(dtype=str)).astype(str) != "File Creation Time"]
        df = df[df.get("ETF", "N") == "N"] if "ETF" in df.columns else df
        # Keep only NYSE and NYSE ARCA
        if "Exchange" in df.columns:
            df = df[df["Exchange"].isin(["N", "A", "P"])]
        sym_col = "ACT Symbol" if "ACT Symbol" in df.columns else "Symbol"
        name_col = "Security Name" if "Security Name" in df.columns else "Company Name"
        if sym_col not in df.columns:
            return pd.DataFrame()
        df["Ticker"] = normalize_ticker_series(df[sym_col])
        df["Company"] = df[name_col] if name_col in df.columns else ""
        df["Sector"] = ""
        df["SubIndustry"] = ""
        return df[["Ticker", "Company", "Sector", "SubIndustry"]].dropna(subset=["Ticker"]).reset_index(drop=True)
    except Exception as e:
        print(f"  [WARN] NYSE fetch failed: {e}")
        return pd.DataFrame()


def build_full_us_universe():
    """
    Builds 4 exchange universes + ETF universe.
    Returns dict: {exchange_code -> DataFrame}
    """
    universes = {}

    print("  Fetching S&P 500...")
    try:
        universes["SP500"] = get_sp500_constituents()
        print(f"    SP500: {len(universes['SP500'])} tickers")
    except Exception as e:
        print(f"    SP500 failed: {e}")
        universes["SP500"] = pd.DataFrame()

    print("  Fetching NASDAQ (broad)...")
    try:
        nasdaq_raw = get_nasdaq_listed_common()
        universes["NASDAQ"] = nasdaq_raw
        print(f"    NASDAQ: {len(universes['NASDAQ'])} tickers")
    except Exception as e:
        print(f"    NASDAQ failed: {e}")
        universes["NASDAQ"] = pd.DataFrame()

    print("  Fetching Russell 2000 proxy (S&P 600)...")
    try:
        universes["RUSSELL"] = get_sp600_constituents()
        print(f"    RUSSELL: {len(universes['RUSSELL'])} tickers")
    except Exception as e:
        print(f"    RUSSELL failed: {e}")
        universes["RUSSELL"] = pd.DataFrame()

    print("  Fetching Dow 30 + NYSE...")
    try:
        dow = get_dow30_constituents()
        nyse = get_nyse_listed()
        universes["DOW_NYSE"] = pd.concat([dow, nyse], ignore_index=True).drop_duplicates(subset=["Ticker"])
        print(f"    DOW_NYSE: {len(universes['DOW_NYSE'])} tickers")
    except Exception as e:
        print(f"    DOW_NYSE failed: {e}")
        universes["DOW_NYSE"] = pd.DataFrame()

    print("  Building ETF universe...")
    universes["ETF"] = get_etf_universe()
    print(f"    ETF: {len(universes['ETF'])} tickers")

    return universes


def run_scan_for_universe(universe_df, universe_label):
    """Run the full EW scan for a given universe DataFrame."""
    tickers_list = universe_df["Ticker"].dropna().unique().tolist()

    r_lt_u, r_mt_u, r_st_u, r_mn_u = [], [], [], []

    print(f"\n{'=' * 72}")
    print(f"SCANNING {universe_label.upper()} ({len(tickers_list)} tickers)")
    print(f"{'=' * 72}")

    def _scan_one_ticker(tkr):
        meta_m = universe_df.loc[universe_df["Ticker"] == tkr]
        if meta_m.empty:
            cpy, sec, sub = "", "", ""
        else:
            row = meta_m.iloc[0]
            cpy  = row.get("Company", "")
            sec  = row.get("Sector", "")
            sub  = row.get("SubIndustry", "")

        out_lt, out_mt, out_st, out_mn = None, None, None, None
        try:
            fund_status = get_fundamental_status_with_history(tkr)
            dfl  = download_data(tkr, 365 * 5, interval="1wk")
            rl   = ew_screen(dfl, "long")
            if rl:
                rl.update({"Ticker": tkr, "Company": cpy, "Sector": sec, "SubIndustry": sub, "Fundamentally strong": fund_status})
                out_lt = rl

            dfm  = download_data(tkr, 365, interval="1d")
            rm   = ew_screen(dfm, "mid")
            if rm:
                rm.update({"Ticker": tkr, "Company": cpy, "Sector": sec, "SubIndustry": sub, "Fundamentally strong": fund_status})
                out_mt = rm

            dfs  = download_data(tkr, 90, interval="1d")
            rs   = ew_screen(dfs, "short")
            if rs:
                rs.update({"Ticker": tkr, "Company": cpy, "Sector": sec, "SubIndustry": sub, "Fundamentally strong": fund_status})
                out_st = rs

            dfmn = download_data_monthly(tkr, years=10)
            rmn  = ew_screen(dfmn, "long")
            if rmn:
                rmn.update({"Ticker": tkr, "Company": cpy, "Sector": sec, "SubIndustry": sub, "Timeframe": "Monthly", "Fundamentally strong": fund_status})
                out_mn = rmn
        except Exception:
            pass

        return tkr, out_lt, out_mt, out_st, out_mn

    completed = 0
    max_workers = min(16, len(tickers_list)) or 1
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {executor.submit(_scan_one_ticker, tkr): tkr for tkr in tickers_list}
        for future in as_completed(futures):
            tkr = futures[future]
            completed += 1
            print(f"  [{completed:04d}/{len(tickers_list)}] {tkr}...", end="\r")
            try:
                _, out_lt, out_mt, out_st, out_mn = future.result()
                if out_lt: r_lt_u.append(out_lt)
                if out_mt: r_mt_u.append(out_mt)
                if out_st: r_st_u.append(out_st)
                if out_mn: r_mn_u.append(out_mn)
            except Exception:
                pass

    print(f"  Done: {len(r_lt_u)} LT | {len(r_mt_u)} MT | {len(r_st_u)} ST | {len(r_mn_u)} Monthly")
    return r_lt_u, r_mt_u, r_st_u, r_mn_u


# ════════════════════════════════════════════════════════════════

# ────────────────────────────────────────────────────────────────
# USER INPUTS — CHANGE ONLY THESE
# ────────────────────────────────────────────────────────────────

CUSTOM_TICKERS = [
    "AAPL", "TSLA", "NVDA", "MSFT", "AMZN",
    "GOOGL", "META", "DELL", "AMD", "NFLX",
    # ── SECTOR ETFs ────────────────────────────────────────────
    "XLK", "XLF", "XLV", "XLE", "XLY", "XLP", "XLI", "XLU", "XLB", "XLRE", "XLC",
    # ── DEFENSE & AEROSPACE ────────────────────────────────────
    "ITA", "PPA", "XAR", "DFEN",
    # ── SEMICONDUCTORS & AI ────────────────────────────────────
    "SOXX", "SMH", "BOTZ", "ROBO", "BUG", "CIBR",
    # ── COMMODITIES & METALS ───────────────────────────────────
    "GLD", "SLV", "USO", "TAN", "ICLN", "URA",
    # ── FIXED INCOME ───────────────────────────────────────────
    "AGG", "TLT", "IEF", "SHY", "LQD", "HYG",
    # ── GEOPOLITICAL / COUNTRY ─────────────────────────────────
    "FXI", "MCHI", "EWG", "EWJ", "EWU", "INDA",
    # ── INDIVIDUAL STOCKS ──────────────────────────────────────
    "ADUR", "ASTS", "FISV", "JD", "PYPL", "STNG", "MRNA",
    "BABA", "UPS", "TGT", "UNH", "NKE", "SOFI", "AVGO",
    "GRAB", "PFE", "QQQ", "SPY", "LLY", "NTRA", "ILMN",
]

CUSTOM_UNIVERSE_NAME = "My Watchlist"  # label shown in Excel tab headers
CUSTOM_UNIVERSE_CODE = "CUSTOM"        # used in output filename

SCRIPT_DIR = os.environ.get("SCRIPT_DIR", os.path.dirname(os.path.abspath(__file__)))
OUTPUT_FILENAME = os.path.join(SCRIPT_DIR, f"Elliott_Wave_{CUSTOM_UNIVERSE_CODE}_Master_Workbook.xlsx")

# Pivot settings
PIVOT_LEFT_BARS  = 5
PIVOT_RIGHT_BARS = 5
PIVOT_NEAR_BARS  = 2

HEADERS = {
    "User-Agent": "ElliottWaveScreener/1.0 (educational use)"
}


CUSTOM_UNIVERSE_NAME = "My Watchlist"
CUSTOM_UNIVERSE_CODE = "CUSTOM"
