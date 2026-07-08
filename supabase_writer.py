"""
supabase_writer.py -- Production version

1. Pushes the Elliott Wave Tomorrow_Buys DataFrame into Supabase (signals).
2. Updates portfolio_prices for tickers held in portfolio_positions,
   so the app can show live-ish unrealized P&L without hitting Yahoo
   Finance directly from the phone.
3. Sends FCM push notifications for new signals and portfolio moves.

INSTALL:
    pip install supabase requests pandas yfinance

ENV VARS (set in Render dashboard):
    SUPABASE_URL
    SUPABASE_SERVICE_KEY
    FCM_SERVER_KEY        (optional)
    FCM_DEVICE_TOKEN      (optional)
"""

import os
import math
import requests
import pandas as pd
import yfinance as yf
from datetime import date
from supabase import create_client, Client

SUPABASE_URL = os.environ["SUPABASE_URL"]
SUPABASE_SERVICE_KEY = os.environ["SUPABASE_SERVICE_KEY"]

FCM_SERVER_KEY = os.environ.get("FCM_SERVER_KEY", "")
FCM_DEVICE_TOKEN = os.environ.get("FCM_DEVICE_TOKEN", "")

_client: Client = create_client(SUPABASE_URL, SUPABASE_SERVICE_KEY)


def _clean_value(v):
    if v is None:
        return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    return v


def _row_to_record(row: dict, scan_date: str, universe_code: str = "CUSTOM") -> dict:
    return {
        "scan_date":            scan_date,
        "ticker":               row.get("Ticker"),
        "company":              row.get("Company"),
        "sector":               row.get("Sector"),
        "sub_industry":         row.get("SubIndustry"),
        "timeframe":            row.get("Timeframe"),
        "current_price":        _clean_value(row.get("CurrentPrice")),
        "tomorrow_buy_rank":    _clean_value(row.get("TomorrowBuyRank") or row.get("Tomorrow_Buy_Rank")),
        "ew_score":             _clean_value(row.get("EWScore") or row.get("EW_Score")),
        "trade_quality":        row.get("TradeQuality"),
        "elliott_state":        row.get("ElliottState"),
        "dow_ma_score":         _clean_value(row.get("DowMAScore")),
        "obv_divergence":       row.get("OBVDivergence"),
        "macd_signal":          row.get("MACDSignal"),
        "ideal_entry_price":    _clean_value(row.get("IdealEntryPrice")),
        "pct_to_ideal_entry":   _clean_value(row.get("PcttoIdealEntry")),
        "pullback_buy_zone":    row.get("PullbackBuyZone"),
        "stop_loss":            _clean_value(row.get("StopLoss")),
        "pct_to_stop":          _clean_value(row.get("PcttoStop")),
        "current_wave_target":  _clean_value(row.get("CurrentWaveTarget")),
        "pct_to_target":        _clean_value(row.get("PcttoTarget")),
        "extension_target":     _clean_value(row.get("ExtensionTarget")),
        "recommended_action":   row.get("RecommendedAction"),
        "beginner_note":        row.get("BeginnerNote"),
        "key_signals":          row.get("KeySignals"),
        "universe":             row.get("Universe", universe_code),
    }


def push_tomorrow_buys_to_supabase(df_tomorrow_buys: pd.DataFrame, send_alert: bool = True, universe_code: str = "CUSTOM"):
    if df_tomorrow_buys is None or df_tomorrow_buys.empty:
        print("No Tomorrow_Buys rows to push.")
        return

    scan_date = date.today().isoformat()
    records = [_row_to_record(r, scan_date, universe_code) for r in df_tomorrow_buys.to_dict(orient="records")]

    batch_size = 500
    for i in range(0, len(records), batch_size):
        batch = records[i:i + batch_size]
        _client.table("tomorrow_buys").upsert(
            batch, on_conflict="scan_date,ticker,timeframe,universe"
        ).execute()

    print(f"Pushed {len(records)} Tomorrow_Buys rows to Supabase for {scan_date} (universe={universe_code}).")

    if send_alert:
        _check_and_send_signal_alert()


def write_tomorrow_buys(df_tomorrow_buys: pd.DataFrame, universe_code: str = "CUSTOM"):
    """Alias used by run_scanner.py (per-index matrix jobs)."""
    push_tomorrow_buys_to_supabase(df_tomorrow_buys, send_alert=True, universe_code=universe_code)


def write_scan_metadata(universe_code: str, ticker_count: int, buy_count: int):
    """Lightweight scan-run log, useful for the website to show 'last scanned' per index."""
    try:
        _client.table("scan_metadata").upsert({
            "universe": universe_code,
            "scan_date": date.today().isoformat(),
            "ticker_count": ticker_count,
            "buy_count": buy_count,
        }, on_conflict="universe,scan_date").execute()
        print(f"Scan metadata logged for {universe_code}: {ticker_count} tickers, {buy_count} buys.")
    except Exception as e:
        print(f"[WARN] Could not write scan_metadata (non-fatal): {e}")


def _check_and_send_signal_alert():
    resp = _client.table("v_top_buy_signals").select("*").execute()
    top_signals = resp.data or []

    if not top_signals:
        print("No signals matched the Buy/Build Position filter today.")
        return

    tickers = ", ".join([s["ticker"] for s in top_signals])
    send_fcm_push(
        title=f"{len(top_signals)} New Buy Signal(s) Today",
        body=f"Top picks: {tickers}",
    )


def update_portfolio_prices_and_check_alerts():
    positions_resp = _client.table("portfolio_positions").select("ticker").eq("status", "OPEN").execute()
    tickers = sorted(set(r["ticker"] for r in (positions_resp.data or [])))

    if not tickers:
        print("No open portfolio positions to price.")
        return

    today = date.today().isoformat()
    alerts = []

    for ticker in tickers:
        try:
            hist = yf.Ticker(ticker).history(period="5d")
            if hist.empty:
                continue
            last_price = float(hist["Close"].iloc[-1])

            _client.table("portfolio_prices").upsert({
                "ticker": ticker,
                "current_price": last_price,
                "price_date": today,
            }, on_conflict="ticker").execute()

            pos_resp = _client.table("portfolio_positions").select("*").eq("ticker", ticker).eq("status", "OPEN").execute()
            for pos in (pos_resp.data or []):
                entry = float(pos["entry_price"])
                pnl_pct = ((last_price - entry) / entry) * 100 if entry else 0
                if pnl_pct <= -8:
                    alerts.append(f"{ticker} down {pnl_pct:.1f}% from entry (${entry:.2f} -> ${last_price:.2f})")
                elif pnl_pct >= 20:
                    alerts.append(f"{ticker} up {pnl_pct:.1f}% from entry (${entry:.2f} -> ${last_price:.2f})")
        except Exception as e:
            print(f"[WARN] Could not update price for {ticker}: {e}")

    print(f"Updated prices for {len(tickers)} portfolio tickers.")

    if alerts:
        send_fcm_push(title="Portfolio Alert", body="; ".join(alerts[:3]))


def send_fcm_push(title: str, body: str):
    if not FCM_SERVER_KEY or not FCM_DEVICE_TOKEN:
        print("FCM not configured. Skipping push.")
        return

    url = "https://fcm.googleapis.com/fcm/send"
    headers = {
        "Authorization": f"key={FCM_SERVER_KEY}",
        "Content-Type": "application/json",
    }
    payload = {
        "to": FCM_DEVICE_TOKEN,
        "notification": {"title": title, "body": body, "sound": "default"},
        "data": {"type": "ELLIOTT_WAVE_ALERT"},
    }

    r = requests.post(url, headers=headers, json=payload, timeout=15)
    if r.status_code == 200:
        print("Push notification sent.")
    else:
        print(f"FCM push failed: {r.status_code} {r.text}")
