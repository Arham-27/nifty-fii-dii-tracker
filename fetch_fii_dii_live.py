#!/usr/bin/env python3
"""
Nifty 50, FII/DII Cash, F&O Participant OI (Calls/Puts/Futures) & Bulk/Block Deals Updater

Fetches from NSE (one-shot for GitHub Actions/cron, or continuous --watch mode):
1. Live Nifty 50 snapshot -> printed & attached to FII/DII cash rows
2. Provisional FII/DII Cash Market totals -> fii_dii_live_data.csv
3. NSE Participant-wise F&O Open Interest (FII, DII, Pro, Client) -> fii_dii_fno_oi.csv
   (Index Futures, Index Calls, Index Puts, Stock Futures, Stock Calls, Stock Puts)
4. NSE FII Derivatives Statistics Excel report -> fii_derivatives_stats_latest.xls
   (Index-wise / segment-wise buy & sell in ₹ Cr)
5. NSE Bulk & Block Deals -> bulk_block_deals_live.csv
   (Specific company names, symbols, institutional client names, buy/sell, value ₹ Cr)

Requirements:
    pip install requests pandas

Usage:
    python fetch_fii_dii_live.py                 # Run once and exit (for GitHub Actions / cron)
    python fetch_fii_dii_live.py --nifty50-only  # Filter Bulk/Block deals to Nifty 50 stocks
    python fetch_fii_dii_live.py --watch         # Continuous loop (default every 300s)
"""

import argparse
import io
import os
import sys
import time
from datetime import datetime, timedelta
from urllib.parse import quote
import pandas as pd
import requests

BASE_URL = "https://www.nseindia.com"
ARCHIVES_URL = "https://nsearchives.nseindia.com"

FII_DII_API = f"{BASE_URL}/api/fiidiiTradeReact"
ALL_INDICES_API = f"{BASE_URL}/api/allIndices"
LARGE_DEALS_API = f"{BASE_URL}/api/snapshot-capital-market-largedeal"
NIFTY50_CONSTITUENTS_API = f"{BASE_URL}/api/equity-stockIndices?index={quote('NIFTY 50')}"

DEFAULT_FII_CSV = "fii_dii_live_data.csv"
DEFAULT_FNO_OI_CSV = "fii_dii_fno_oi.csv"
DEFAULT_DEALS_CSV = "bulk_block_deals_live.csv"
DEFAULT_FII_STATS_XLS = "fii_derivatives_stats_latest.xls"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": f"{BASE_URL}/reports/fii-dii",
    "Connection": "keep-alive",
}


class NSEClient:
    """Lightweight NSE session manager with automatic cookie refresh."""

    def __init__(self, timeout: int = 12):
        self.timeout = timeout
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self.refresh_cookies()

    def refresh_cookies(self) -> None:
        resp = self.session.get(BASE_URL, timeout=self.timeout)
        resp.raise_for_status()

    def get(self, url: str) -> requests.Response:
        resp = self.session.get(url, timeout=self.timeout)
        if resp.status_code in (401, 403):
            self.refresh_cookies()
            resp = self.session.get(url, timeout=self.timeout)
        return resp

    def get_json(self, url: str):
        resp = self.get(url)
        resp.raise_for_status()
        return resp.json()


def _to_float(val, default: float = 0.0) -> float:
    try:
        return float(str(val).replace(",", "").strip())
    except (TypeError, ValueError):
        return default


def _to_int(val, default: int = 0) -> int:
    return int(round(_to_float(val, default)))


def fetch_nifty50(client: NSEClient) -> dict:
    payload = client.get_json(ALL_INDICES_API)
    for item in payload.get("data", []):
        if str(item.get("index", "")).strip().upper() == "NIFTY 50":
            return {
                "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "Nifty50_Last": float(item.get("last", 0.0)),
                "Nifty50_Change": float(item.get("variation", 0.0)),
                "Nifty50_Pct_Change": float(item.get("percentChange", 0.0)),
            }
    raise ValueError("NIFTY 50 entry not found in allIndices response.")


def fetch_nifty50_symbols(client: NSEClient) -> set[str]:
    payload = client.get_json(NIFTY50_CONSTITUENTS_API)
    return {
        str(item.get("symbol", "")).strip().upper()
        for item in payload.get("data", [])
        if str(item.get("symbol", "")).strip().upper() not in ("", "NIFTY 50")
    }


def fetch_fii_dii_cash(client: NSEClient) -> dict:
    data = client.get_json(FII_DII_API)
    if not isinstance(data, list) or not data:
        raise ValueError(f"Unexpected FII/DII payload: {data!r}")

    row = {
        "Date": None,
        "FII_Buy_Cr": None,
        "FII_Sell_Cr": None,
        "FII_Net_Cr": None,
        "DII_Buy_Cr": None,
        "DII_Sell_Cr": None,
        "DII_Net_Cr": None,
        "Combined_FII_DII_Net_Cr": None,
    }
    for entry in data:
        cat = str(entry.get("category", "")).upper()
        if entry.get("date") and not row["Date"]:
            row["Date"] = str(entry["date"]).strip()
        buy_val = _to_float(entry.get("buyValue"))
        sell_val = _to_float(entry.get("sellValue"))
        net_val = _to_float(entry.get("netValue"))
        if "FII" in cat or "FPI" in cat:
            row["FII_Buy_Cr"], row["FII_Sell_Cr"], row["FII_Net_Cr"] = buy_val, sell_val, net_val
        elif "DII" in cat:
            row["DII_Buy_Cr"], row["DII_Sell_Cr"], row["DII_Net_Cr"] = buy_val, sell_val, net_val

    if row["FII_Net_Cr"] is not None and row["DII_Net_Cr"] is not None:
        row["Combined_FII_DII_Net_Cr"] = round(row["FII_Net_Cr"] + row["DII_Net_Cr"], 2)
    row["Fetched_At"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return row


def fetch_participant_oi(client: NSEClient, lookback_days: int = 5) -> list[dict]:
    today = datetime.now()
    for offset in range(lookback_days):
        dt = today - timedelta(days=offset)
        if dt.weekday() >= 5:
            continue
        ddmmyyyy = dt.strftime("%d%m%Y")
        date_label = dt.strftime("%d-%b-%Y")
        url = f"{ARCHIVES_URL}/content/nsccl/fao_participant_oi_{ddmmyyyy}.csv"
        try:
            resp = client.get(url)
            if resp.status_code != 200 or "Client Type" not in resp.text:
                continue
        except Exception:
            continue

        raw_df = pd.read_csv(io.StringIO(resp.text), skiprows=1)
        raw_df.columns = [c.strip() for c in raw_df.columns]

        fetched_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rows = []
        for _, r in raw_df.iterrows():
            participant = str(r.iloc[0]).strip()
            if not participant or participant.upper() == "TOTAL":
                continue

            idx_fut_l = _to_int(r.get("Future Index Long", 0))
            idx_fut_s = _to_int(r.get("Future Index Short", 0))
            stk_fut_l = _to_int(r.get("Future Stock Long", 0))
            stk_fut_s = _to_int(r.get("Future Stock Short", 0))
            idx_call_l = _to_int(r.get("Option Index Call Long", 0))
            idx_call_s = _to_int(r.get("Option Index Call Short", 0))
            idx_put_l = _to_int(r.get("Option Index Put Long", 0))
            idx_put_s = _to_int(r.get("Option Index Put Short", 0))
            stk_call_l = _to_int(r.get("Option Stock Call Long", 0))
            stk_call_s = _to_int(r.get("Option Stock Call Short", 0))
            stk_put_l = _to_int(r.get("Option Stock Put Long", 0))
            stk_put_s = _to_int(r.get("Option Stock Put Short", 0))

            tot_idx_fut = idx_fut_l + idx_fut_s
            long_pct = round((idx_fut_l / tot_idx_fut) * 100, 2) if tot_idx_fut else 0.0

            rows.append({
                "Date": date_label,
                "Participant": participant,
                "Idx_Fut_Long": idx_fut_l,
                "Idx_Fut_Short": idx_fut_s,
                "Idx_Fut_Net": idx_fut_l - idx_fut_s,
                "Idx_Fut_Long_Pct": long_pct,
                "Idx_Call_Long": idx_call_l,
                "Idx_Call_Short": idx_call_s,
                "Idx_Call_Net": idx_call_l - idx_call_s,
                "Idx_Put_Long": idx_put_l,
                "Idx_Put_Short": idx_put_s,
                "Idx_Put_Net": idx_put_l - idx_put_s,
                "Stk_Fut_Long": stk_fut_l,
                "Stk_Fut_Short": stk_fut_s,
                "Stk_Fut_Net": stk_fut_l - stk_fut_s,
                "Stk_Call_Long": stk_call_l,
                "Stk_Call_Short": stk_call_s,
                "Stk_Call_Net": stk_call_l - stk_call_s,
                "Stk_Put_Long": stk_put_l,
                "Stk_Put_Short": stk_put_s,
                "Stk_Put_Net": stk_put_l - stk_put_s,
                "Fetched_At": fetched_at,
            })

        if rows:
            return rows

    raise RuntimeError("Could not find recent fao_participant_oi_*.csv on nsearchives.")


def download_fii_derivatives_stats(client: NSEClient, out_path: str, lookback_days: int = 5) -> str | None:
    today = datetime.now()
    for offset in range(lookback_days):
        dt = today - timedelta(days=offset)
        if dt.weekday() >= 5:
            continue
        stamp = dt.strftime("%d-%b-%Y")
        url = f"{ARCHIVES_URL}/content/fo/fii_stats_{stamp}.xls"
        try:
            resp = client.get(url)
            if resp.status_code == 200 and len(resp.content) > 1000:
                with open(out_path, "wb") as f:
                    f.write(resp.content)
                return stamp
        except Exception:
            continue
    return None


def fetch_bulk_block_deals(client: NSEClient, nifty50_symbols: set[str] | None = None) -> list[dict]:
    payload = client.get_json(LARGE_DEALS_API)
    if not isinstance(payload, dict):
        raise ValueError(f"Unexpected large deals payload: {type(payload)}")

    fetched_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = []
    for key, label in [("BULK_DEALS_DATA", "BULK"), ("BLOCK_DEALS_DATA", "BLOCK")]:
        for entry in payload.get(key) or []:
            sym = str(entry.get("symbol", "")).strip().upper()
            if not sym:
                continue
            if nifty50_symbols is not None and sym not in nifty50_symbols:
                continue
            qty = _to_float(entry.get("qty"))
            price = _to_float(entry.get("watp"))
            rows.append({
                "Date": str(entry.get("date", "")).strip(),
                "Deal_Type": label,
                "Symbol": sym,
                "Company_Name": str(entry.get("name", "")).strip(),
                "Client_Name": str(entry.get("clientName", "")).strip(),
                "Buy_Sell": str(entry.get("buySell", "")).strip().upper(),
                "Quantity": int(round(qty)),
                "Price": round(price, 2),
                "Value_Cr": round((qty * price) / 1e7, 2) if qty and price else 0.0,
                "Remarks": str(entry.get("remarks", "") or "").strip(),
                "Fetched_At": fetched_at,
            })
    return rows


def upsert_csv(rows: list[dict], csv_path: str, dedup_cols: list[str], sort_extra: str | None = None) -> tuple[pd.DataFrame, int]:
    new_df = pd.DataFrame(rows)
    if new_df.empty:
        if os.path.exists(csv_path) and os.path.getsize(csv_path) > 0:
            return pd.read_csv(csv_path), 0
        return new_df, 0

    if os.path.exists(csv_path) and os.path.getsize(csv_path) > 0:
        existing_df = pd.read_csv(csv_path)
        before = len(existing_df)
        combined = pd.concat([existing_df, new_df], ignore_index=True)
        combined = combined.drop_duplicates(subset=dedup_cols, keep="last")
        added = max(0, len(combined) - before)
    else:
        combined = new_df.drop_duplicates(subset=dedup_cols, keep="last")
        added = len(combined)

    combined["_sort_date"] = pd.to_datetime(combined["Date"], format="mixed", dayfirst=True, errors="coerce")
    sort_cols = ["_sort_date"] + ([sort_extra] if sort_extra else [])
    asc = [False] + ([False] if sort_extra else [])
    combined = combined.sort_values(sort_cols, ascending=asc, na_position="last").drop(columns=["_sort_date"])
    combined.to_csv(csv_path, index=False)
    return combined, added


def run_cycle(client: NSEClient, args, nifty50_symbols: set[str] | None) -> None:
    nifty = None
    try:
        nifty = fetch_nifty50(client)
        print(
            f"[NIFTY 50] {nifty['Nifty50_Last']:,.2f} "
            f"({nifty['Nifty50_Change']:+.2f} / {nifty['Nifty50_Pct_Change']:+.2f}%)"
        )
    except Exception as exc:
        print(f"[WARN] Nifty 50 error: {exc}", file=sys.stderr)

    try:
        fii = fetch_fii_dii_cash(client)
        if nifty:
            fii["Nifty50_Last"] = nifty["Nifty50_Last"]
            fii["Nifty50_Pct_Change"] = nifty["Nifty50_Pct_Change"]
        df, _ = upsert_csv([fii], args.fii_csv, dedup_cols=["Date"])
        print(
            f"[CASH FII/DII] {fii['Date']} | FII: {fii['FII_Net_Cr']:+,.2f} Cr | "
            f"DII: {fii['DII_Net_Cr']:+,.2f} Cr | Comb: {fii['Combined_FII_DII_Net_Cr']:+,.2f} Cr "
            f"-> {args.fii_csv} ({len(df)} rows)"
        )
    except Exception as exc:
        print(f"[WARN] FII/DII cash error: {exc}", file=sys.stderr)

    try:
        oi_rows = fetch_participant_oi(client)
        oi_df, added = upsert_csv(oi_rows, args.fno_csv, dedup_cols=["Date", "Participant"])
        fii_oi = next((r for r in oi_rows if r["Participant"].upper() == "FII"), None)
        if fii_oi:
            print(
                f"[F&O OI] {fii_oi['Date']} | FII Idx Fut: {fii_oi['Idx_Fut_Net']:+,} ({fii_oi['Idx_Fut_Long_Pct']}% long) | "
                f"Idx Call: {fii_oi['Idx_Call_Net']:+,} | Idx Put: {fii_oi['Idx_Put_Net']:+,} | "
                f"Stk Fut: {fii_oi['Stk_Fut_Net']:+,} -> {args.fno_csv} ({len(oi_df)} rows, +{added})"
            )
    except Exception as exc:
        print(f"[WARN] Participant F&O OI error: {exc}", file=sys.stderr)

    try:
        stats_date = download_fii_derivatives_stats(client, args.stats_xls)
        if stats_date:
            print(f"[FII STATS XLS] Saved index-wise F&O stats for {stats_date} -> {args.stats_xls}")
    except Exception as exc:
        print(f"[WARN] FII derivatives stats XLS error: {exc}", file=sys.stderr)

    try:
        deals = fetch_bulk_block_deals(client, nifty50_symbols=nifty50_symbols)
        deals_df, added = upsert_csv(
            deals,
            args.deals_csv,
            dedup_cols=["Date", "Deal_Type", "Symbol", "Client_Name", "Buy_Sell", "Quantity", "Price"],
            sort_extra="Value_Cr",
        )
        print(f"[BULK/BLOCK DEALS] {len(deals)} fetched (+{added} new) -> {args.deals_csv} ({len(deals_df)} rows)")
    except Exception as exc:
        print(f"[WARN] Bulk/Block deals error: {exc}", file=sys.stderr)


def main():
    parser = argparse.ArgumentParser(description="NSE Nifty 50 + FII/DII Cash + F&O OI + Bulk/Block Deals updater.")
    parser.add_argument("--fii-csv", default=DEFAULT_FII_CSV)
    parser.add_argument("--fno-csv", default=DEFAULT_FNO_OI_CSV)
    parser.add_argument("--deals-csv", default=DEFAULT_DEALS_CSV)
    parser.add_argument("--stats-xls", default=DEFAULT_FII_STATS_XLS)
    parser.add_argument("--nifty50-only", action="store_true", help="Filter Bulk/Block deals to Nifty 50 symbols")
    parser.add_argument("--watch", action="store_true", help="Keep running in a loop")
    parser.add_argument("--interval", type=int, default=300, help="Loop interval in seconds (default: 300)")
    args = parser.parse_args()

    try:
        client = NSEClient()
    except Exception as exc:
        print(f"[WARN] Initial cookie fetch failed ({exc}). Continuing...")
        client = NSEClient.__new__(NSEClient)
        client.timeout = 12
        client.session = requests.Session()
        client.session.headers.update(HEADERS)

    nifty50_symbols = None
    if args.nifty50_only:
        try:
            nifty50_symbols = fetch_nifty50_symbols(client)
            print(f"[INFO] Filtering Bulk/Block deals to {len(nifty50_symbols)} Nifty 50 stocks.")
        except Exception as exc:
            print(f"[WARN] Could not load Nifty 50 list ({exc}); saving all stocks.")

    if not args.watch:
        run_cycle(client, args, nifty50_symbols)
        return

    print(f"[INFO] Watching every {args.interval}s (Ctrl+C to stop)...")
    try:
        while True:
            print(f"\n--- {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ---")
            run_cycle(client, args, nifty50_symbols)
            time.sleep(max(30, args.interval))
    except KeyboardInterrupt:
        print("\n[INFO] Stopped by user.")


if __name__ == "__main__":
    main()