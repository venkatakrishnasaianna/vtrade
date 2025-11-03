"""Poll last traded prices for the watchlist maintained in Book.xlsx.

The script reads instrument names from the `LTP` sheet, queries the Tradehull
wrapper for Dhan, and writes the latest prices together with a timestamp back to
Excel. Use it as a lightweight alternative to the websocket feed when you only
need periodic refreshes.
"""

from __future__ import annotations

import argparse
import os
import time
from datetime import datetime
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pandas as pd
import xlwings as xw
from dotenv import load_dotenv

from Dhan_Tradehull import Tradehull

load_dotenv()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_BOOK_PATH = os.path.join(BASE_DIR, "Book.xlsx")
WATCHLIST_SHEET_NAME = "LTP"
DEFAULT_HEADERS = ["Script Name", "Exchange", "LTP", "Last Updated"]


class CredentialError(RuntimeError):
    """Raised when required credentials are missing."""


class WorkbookConnectionError(RuntimeError):
    """Raised when the Excel workbook cannot be accessed."""


class WatchlistWorkbook:
    """Wrapper around xlwings to keep the watchlist sheet updated."""

    def __init__(self, workbook_path: str = EXCEL_BOOK_PATH, sheet_name: str = WATCHLIST_SHEET_NAME):
        self.workbook_path = workbook_path
        self.sheet_name = sheet_name
        self.book: Optional[xw.Book] = None
        self.sheet: Optional[xw.Sheet] = None
        self._connect()

    def _connect(self) -> None:
        if self.book:
            try:
                _ = self.book.app
                _ = self.book.sheets
            except (AttributeError, xw.XlwingsError):
                self.book = None
                self.sheet = None

        if not self.book:
            if os.path.exists(self.workbook_path):
                self.book = xw.Book(self.workbook_path)
            else:
                self.book = xw.Book()
                self.book.sheets[0].name = self.sheet_name
                self.book.save(self.workbook_path)

        try:
            self.sheet = self.book.sheets[self.sheet_name]
        except (KeyError, xw.XlwingsError):
            self.sheet = self.book.sheets.add(self.sheet_name)

        self._ensure_headers()

    def _ensure_headers(self) -> None:
        if not self.sheet:
            return
        self.sheet.range("A1").value = [DEFAULT_HEADERS]

    def read_watchlist(self) -> List[str]:
        self._connect()
        if not self.sheet:
            raise WorkbookConnectionError("Workbook not connected")

        data = self.sheet.range("A1").expand().options(pd.DataFrame, header=1, index=False).value
        if data is None or data.empty:
            return []

        data["Script Name"] = data["Script Name"].fillna("").astype(str).str.strip()
        symbols = data[data["Script Name"] != ""]["Script Name"].str.upper().tolist()
        return symbols

    def write_snapshot(self, symbols: Sequence[str], ltp_data: Dict[str, Optional[float]], timestamp: datetime) -> None:
        self._connect()
        if not self.sheet:
            raise WorkbookConnectionError("Workbook not connected")

        for row_index, symbol in enumerate(symbols, start=2):
            price = ltp_data.get(symbol)
            self.sheet.range(f"C{row_index}").value = float(price) if price is not None else None
            self.sheet.range(f"D{row_index}").value = timestamp.strftime("%Y-%m-%d %H:%M:%S")

        if not symbols:
            self.sheet.range("C2").expand("table").clear_contents()

    def close(self) -> None:
        if self.book:
            try:
                self.book.save(self.workbook_path)
            finally:
                self.book.close()
        self.book = None
        self.sheet = None


def load_credentials() -> Tuple[str, str]:
    client_code = os.getenv("CLIENT_CODE")
    token_id = os.getenv("TOKEN_ID")
    missing = [
        name
        for name, value in (("CLIENT_CODE", client_code), ("TOKEN_ID", token_id))
        if not value
    ]
    if missing:
        raise CredentialError(f"Missing required environment variables: {', '.join(missing)}")
    return client_code, token_id  # type: ignore[return-value]


def create_tradehull_client() -> Tradehull:
    client_code, token_id = load_credentials()
    return Tradehull(client_code, token_id)


def extract_price(entry: object) -> Optional[float]:
    if isinstance(entry, (int, float)):
        return float(entry)
    if isinstance(entry, dict):
        for key in ("ltp", "LTP", "last_price", "last_traded_price", "ltpPrice", "ltp_price", "close", "price"):
            value = entry.get(key)
            if isinstance(value, (int, float)):
                return float(value)
        return None
    return None


def fetch_ltp_snapshot(client: Tradehull, symbols: Sequence[str]) -> Dict[str, Optional[float]]:
    if not symbols:
        return {}
    try:
        payload = client.get_ltp_data(list(symbols))
    except Exception as exc:
        print(f"Failed to fetch LTP data: {exc}")
        return {symbol: None for symbol in symbols}

    snapshot: Dict[str, Optional[float]] = {}
    for symbol in symbols:
        raw_value = payload.get(symbol)
        snapshot[symbol] = extract_price(raw_value) if raw_value is not None else None
    return snapshot


def resolve_refresh_seconds(cli_value: Optional[int]) -> int:
    if cli_value and cli_value > 0:
        return cli_value
    try:
        env_value = int(os.getenv("LTP_REFRESH_SECONDS", "5"))
        return env_value if env_value > 0 else 5
    except ValueError:
        return 5


def run(interval: int, run_once: bool) -> None:
    workbook = WatchlistWorkbook()
    client = create_tradehull_client()

    try:
        while True:
            symbols = workbook.read_watchlist()
            if not symbols:
                print("No symbols configured in the LTP sheet. Sleeping...")
                if run_once:
                    break
                time.sleep(interval)
                continue

            snapshot = fetch_ltp_snapshot(client, symbols)
            timestamp = datetime.now()
            workbook.write_snapshot(symbols, snapshot, timestamp)
            print(f"[{timestamp:%H:%M:%S}] Updated {len(symbols)} symbols")

            if run_once:
                break
            time.sleep(interval)
    finally:
        workbook.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="Poll Tradehull for last traded prices and update Excel.")
    parser.add_argument("--interval", type=int, help="Refresh interval in seconds (defaults to 5 or LTP_REFRESH_SECONDS).")
    parser.add_argument("--once", action="store_true", help="Fetch prices once and exit instead of looping.")
    args = parser.parse_args()

    interval = resolve_refresh_seconds(args.interval)
    run(interval, args.once)


if __name__ == "__main__":
    main()
