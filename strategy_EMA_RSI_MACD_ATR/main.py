"""Monitor intraday technical signals for a configured instrument.

The module connects to the Tradehull wrapper for Dhan HQ, loads intraday OHLC
data, derives a small set of indicators (EMA, RSI, MACD, ATR), and prints
helpful messages whenever all the rules for a long or short setup align.

The helper functions are separated and documented so the strategy can be
unit-tested or imported elsewhere instead of running the infinite loop on
import.
"""

from __future__ import annotations

import os
from datetime import datetime, time as dt_time
from typing import Any, Dict, Optional, Tuple
from urllib import error as url_error
from urllib import parse, request

import pandas as pd
import talib as ta
import xlwings as xw
from dotenv import load_dotenv

try:
    from pywintypes import com_error  # type: ignore
except ImportError:  # pragma: no cover
    class com_error(Exception):
        pass

from Dhan_Tradehull import Tradehull

load_dotenv()

DEFAULT_EXCHANGE = "NSE"
DEFAULT_INSTRUMENT = "RELIANCE"
DEFAULT_INTERVAL_MINUTES = 5
ATR_PCT_THRESHOLD = 0.0015  # 0.15% of price
TRADING_WINDOW_START = dt_time(10, 15)
TRADING_WINDOW_END = dt_time(14, 30)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_BOOK_PATH = os.path.join(BASE_DIR, "Book.xlsx")
EXCEL_SHEET_NAME = "Strategy Monitor"


class StrategyError(Exception):
    """Base class for strategy specific exceptions."""


class MissingCredentialError(StrategyError):
    """Raised when required environment variables are not present."""


class DataFetchError(StrategyError):
    """Raised when fetching data from Tradehull fails."""


class IndicatorCalculationError(StrategyError):
    """Raised when indicators cannot be calculated from the data provided."""


class ExcelPublisher:
    """Manage Excel updates so the latest snapshot is visible in Book.xlsx."""

    HEADERS = [
        "Timestamp",
        "Instrument",
        "Exchange",
        "Interval (minutes)",
        "Last Close",
        "LTP",
        "EMA 20",
        "EMA 50",
        "RSI 14",
        "MACD",
        "MACD Signal",
        "ATR",
        "ATR Threshold",
        "ATR OK",
        "Time Window OK",
        "Long Ready",
        "Short Ready",
        "Long Signal Active",
        "Short Signal Active",
        "Long Stoploss",
        "Short Stoploss",
    ]

    def __init__(self, workbook_path: str = EXCEL_BOOK_PATH, sheet_name: str = EXCEL_SHEET_NAME):
        self.workbook_path = workbook_path
        self.sheet_name = sheet_name
        self.book: Optional[xw.Book] = None
        self.sheet: Optional[xw.Sheet] = None
        self._connect()

    def _connect(self) -> None:
        """Attach to the Excel workbook, creating it when required."""
        if self._book_is_alive():
            self._ensure_sheet_ready()
            return

        self.book = None
        self.sheet = None

        if not os.path.exists(self.workbook_path) or os.path.getsize(self.workbook_path) == 0:
            self.book = xw.Book()
            default_sheet = self.book.sheets[0]
            default_sheet.name = self.sheet_name
            self.sheet = default_sheet
            self._ensure_sheet_ready()
            self.book.save(self.workbook_path)
            return

        self.book = xw.Book(self.workbook_path)
        self._ensure_sheet_ready()

    def _book_is_alive(self) -> bool:
        if not self.book:
            return False
        try:
            _ = self.book.app  # type: ignore[attr-defined]
            _ = self.book.sheets  # poke COM to ensure workbook is accessible
        except (AttributeError, xw.XlwingsError, com_error):
            self.book = None
            self.sheet = None
            return False
        return True

    def _ensure_sheet_ready(self) -> None:
        if not self.book:
            self.sheet = None
            return
        try:
            self.sheet = self.book.sheets[self.sheet_name]
        except KeyError:
            self.sheet = self.book.sheets.add(self.sheet_name, after=self.book.sheets[-1])
            self._write_headers()
            return

        if self.sheet:
            self._write_headers()


    def _write_headers(self) -> None:
        """Ensure the sheet has the expected header row."""
        if not self.sheet:
            return
        self.sheet.range("A1").value = [self.HEADERS]

    @staticmethod
    def _format_bool(value: bool) -> str:
        return "Yes" if value else "No"

    def publish(self, payload: Dict[str, Any]) -> None:
        """Write the latest snapshot into Excel."""
        self._connect()
        if not self.sheet:
            return

        row_values = [
            payload["timestamp"],
            payload["instrument"],
            payload["exchange"],
            payload["interval_minutes"],
            payload["last_close"],
            payload["ltp"],
            payload["ema_20"],
            payload["ema_50"],
            payload["rsi_14"],
            payload["macd"],
            payload["macd_signal"],
            payload["atr"],
            payload["atr_threshold"],
            self._format_bool(payload["atr_ok"]),
            self._format_bool(payload["time_ok"]),
            self._format_bool(payload["long_ready"]),
            self._format_bool(payload["short_ready"]),
            self._format_bool(payload["long_signal_active"]),
            self._format_bool(payload["short_signal_active"]),
            payload["long_stoploss"],
            payload["short_stoploss"],
        ]
        self.sheet.range("A2").value = [row_values]

        status_message = payload.get("status_message")
        if status_message:
            self.sheet.range("A4").value = status_message
        else:
            self.sheet.range("A4").value = None


def load_credentials() -> Tuple[str, str]:
    """Return the Tradehull credentials sourced from the environment.

    Raises:
        MissingCredentialError: When either CLIENT_CODE or TOKEN_ID is absent.
    """
    client_code = os.getenv("CLIENT_CODE")
    token_id = os.getenv("TOKEN_ID")
    missing = []
    if not client_code:
        missing.append("CLIENT_CODE")
    if not token_id:
        missing.append("TOKEN_ID")
    if missing:
        missing_vars = ", ".join(missing)
        raise MissingCredentialError(
            f"Missing environment variables required for authentication: {missing_vars}"
        )
    return client_code, token_id  # type: ignore[return-value]


def load_telegram_settings() -> Optional[Tuple[str, str]]:
    """Return Telegram credentials when both required variables are configured."""
    bot_token = os.getenv("TELEGRAM_BOT_TOKEN")
    chat_id = os.getenv("TELEGRAM_CHAT_ID")
    if bot_token and chat_id:
        return bot_token, chat_id
    return None


def dispatch_telegram_alert(message: str, telegram_settings: Optional[Tuple[str, str]]) -> None:
    """Send a Telegram alert using the Bot HTTP API while keeping the loop resilient."""
    if not telegram_settings:
        return
    bot_token, chat_id = telegram_settings
    payload = parse.urlencode({"chat_id": chat_id, "text": message})
    api_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
    try:
        request.urlopen(api_url, data=payload.encode("utf-8"), timeout=10)
    except url_error.URLError as exc:  # pragma: no cover
        print(f"Failed to deliver Telegram alert: {exc}")


def create_tradehull_client() -> Tradehull:
    """Instantiate and return the Tradehull client with validated credentials."""
    client_code, token_id = load_credentials()
    return Tradehull(client_code, token_id)


def fetch_market_snapshot(
    client: Tradehull, instrument: str, exchange: str, interval_minutes: int
) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """Retrieve intraday OHLC data and last traded price for an instrument.

    Args:
        client: Connected Tradehull client.
        instrument: Symbol to request.
        exchange: Exchange code recognised by Tradehull.
        interval_minutes: Candle interval in minutes.

    Raises:
        DataFetchError: If Tradehull is unable to return the requested data.
    """
    try:
        intraday_ohlc = client.get_intraday_data(instrument, exchange, interval_minutes)
        ltp = client.get_ltp_data(names=instrument)
    except Exception as exc:  # Tradehull wraps multiple underlying APIs.
        raise DataFetchError(
            f"Unable to fetch intraday snapshot for {instrument} on {exchange}"
        ) from exc

    if instrument not in ltp:
        raise DataFetchError(
            f"LTP response did not contain the instrument '{instrument}'."
        )

    return intraday_ohlc, ltp


def extract_last_traded_price(ltp_payload: Dict[str, Any], instrument: str) -> float:
    """Best-effort extraction of the numeric LTP value from the Tradehull payload."""
    price_entry = ltp_payload[instrument]
    if isinstance(price_entry, (int, float)):
        return float(price_entry)
    if isinstance(price_entry, dict):
        for key in (
            "ltp",
            "LTP",
            "last_traded_price",
            "ltpPrice",
            "ltp_price",
            "price",
            "close",
            "last_price",
        ):
            value = price_entry.get(key)
            if value is not None:
                try:
                    return float(value)
                except (TypeError, ValueError):
                    continue
    raise DataFetchError(f"Unable to locate a numeric LTP for {instrument} in the response.")


def compute_indicators(intraday_ohlc: pd.DataFrame) -> Dict[str, float]:
    """Calculate the indicator values required by the trading rules.

    Args:
        intraday_ohlc: DataFrame containing at least the columns close, high, low.

    Raises:
        IndicatorCalculationError: If the data is insufficient or contains NaNs.
    """
    required_columns = {"close", "high", "low"}
    if not required_columns.issubset(intraday_ohlc.columns):
        missing = required_columns - set(intraday_ohlc.columns)
        raise IndicatorCalculationError(
            f"Intraday data missing required columns: {', '.join(sorted(missing))}"
        )

    close = intraday_ohlc["close"].values
    high = intraday_ohlc["high"].values
    low = intraday_ohlc["low"].values

    if len(close) < 52:
        raise IndicatorCalculationError(
            "At least 52 candles are required to compute the indicators."
        )

    ema_20 = ta.EMA(close, timeperiod=20)
    ema_50 = ta.EMA(close, timeperiod=50)
    rsi_14 = ta.RSI(close, timeperiod=14)
    macd_line, signal_line, _ = ta.MACD(close, fastperiod=12, slowperiod=26, signalperiod=9)
    atr = ta.ATR(high, low, close, timeperiod=14)

    latest_values = {
        "ema_20": ema_20[-1],
        "ema_20_prev": ema_20[-2],
        "ema_50": ema_50[-1],
        "ema_50_prev": ema_50[-2],
        "rsi": rsi_14[-1],
        "rsi_prev": rsi_14[-2],
        "macd": macd_line[-1],
        "macd_prev": macd_line[-2],
        "macd_signal": signal_line[-1],
        "macd_signal_prev": signal_line[-2],
        "atr": atr[-1],
        "close": float(close[-1]),
    }

    if any(pd.isna(value) for value in latest_values.values()):
        raise IndicatorCalculationError(
            "Indicator computation produced NaN values, typically due to insufficient history."
        )

    return latest_values


def monitor_strategy(
    instrument: str = DEFAULT_INSTRUMENT,
    exchange: str = DEFAULT_EXCHANGE,
    interval_minutes: int = DEFAULT_INTERVAL_MINUTES,
) -> None:
    """Continuously evaluate the technical indicator rules for the given instrument."""
    tradehull_client = create_tradehull_client()
    excel_publisher = ExcelPublisher()
    telegram_settings = load_telegram_settings()
    telegram_enabled = telegram_settings is not None
    if not telegram_enabled:
        print("Telegram alerts disabled: set TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID to enable messages.")
    else:
        print("Telegram alerts enabled; notifications will be sent on new signals.")
        start_timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        startup_message = (
            f"Started algo at {start_timestamp} for "
            f"{instrument} ({exchange}, {interval_minutes}m)."
        )
        dispatch_telegram_alert(startup_message, telegram_settings)

    long_flags = {"ema": False, "rsi": False, "macd": False}
    short_flags = {"ema": False, "rsi": False, "macd": False}
    atr_ready = False
    time_window_active = False
    long_signal_active = False
    short_signal_active = False

    while True:
        try:
            intraday_ohlc, ltp = fetch_market_snapshot(
                tradehull_client, instrument, exchange, interval_minutes
            )
            indicators = compute_indicators(intraday_ohlc)
            ltp_value = extract_last_traded_price(ltp, instrument)
        except StrategyError as exc:
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            print(f"[{timestamp}] {exc}")
            continue

        latest_close = indicators["close"]
        atr_value = indicators["atr"]

        loop_timestamp = datetime.now()
        timestamp_str = loop_timestamp.strftime("%Y-%m-%d %H:%M:%S")
        current_time = loop_timestamp.time()
        time_condition = TRADING_WINDOW_START <= current_time <= TRADING_WINDOW_END
        if time_condition and not time_window_active:
            print("Time filter condition met (within 10:15 AM - 2:30 PM).")
        elif not time_condition and time_window_active:
            print("Time filter condition no longer met (outside 10:15 AM - 2:30 PM).")
        time_window_active = time_condition

        atr_condition = atr_value > ATR_PCT_THRESHOLD * latest_close
        atr_threshold = ATR_PCT_THRESHOLD * latest_close
        if atr_condition and not atr_ready:
            print(f"ATR condition met (ATR {atr_value:.2f} > {atr_threshold:.2f}).")
        elif not atr_condition and atr_ready:
            print("ATR condition no longer met (ATR below 0.15% of price).")
        atr_ready = atr_condition
        long_stoploss = latest_close - atr_value
        short_stoploss = latest_close + atr_value

        ema_cross_up = indicators["ema_20_prev"] <= indicators["ema_50_prev"] and indicators["ema_20"] > indicators["ema_50"]
        ema_cross_down = indicators["ema_20_prev"] >= indicators["ema_50_prev"] and indicators["ema_20"] < indicators["ema_50"]
        if ema_cross_up:
            long_flags["ema"] = True
            short_flags["ema"] = False
            print("EMA condition met for LONG: EMA20 crossed above EMA50.")
        elif ema_cross_down:
            short_flags["ema"] = True
            long_flags["ema"] = False
            print("EMA condition met for SHORT: EMA20 crossed below EMA50.")
        else:
            if long_flags["ema"] and indicators["ema_20"] < indicators["ema_50"]:
                long_flags["ema"] = False
            if short_flags["ema"] and indicators["ema_20"] > indicators["ema_50"]:
                short_flags["ema"] = False

        rsi_cross_up = indicators["rsi_prev"] <= 45 and indicators["rsi"] > 45
        rsi_cross_down = indicators["rsi_prev"] >= 55 and indicators["rsi"] < 55
        if rsi_cross_up:
            long_flags["rsi"] = True
            short_flags["rsi"] = False
            print("RSI condition met for LONG: RSI crossed above 45.")
        elif rsi_cross_down:
            short_flags["rsi"] = True
            long_flags["rsi"] = False
            print("RSI condition met for SHORT: RSI crossed below 55.")
        else:
            if long_flags["rsi"] and indicators["rsi"] < 45:
                long_flags["rsi"] = False
            if short_flags["rsi"] and indicators["rsi"] > 55:
                short_flags["rsi"] = False

        macd_cross_up = indicators["macd_prev"] <= indicators["macd_signal_prev"] and indicators["macd"] > indicators["macd_signal"]
        macd_cross_down = indicators["macd_prev"] >= indicators["macd_signal_prev"] and indicators["macd"] < indicators["macd_signal"]
        if macd_cross_up:
            long_flags["macd"] = True
            short_flags["macd"] = False
            print("MACD condition met for LONG: MACD line crossed above signal line.")
        elif macd_cross_down:
            short_flags["macd"] = True
            long_flags["macd"] = False
            print("MACD condition met for SHORT: MACD line crossed below signal line.")
        else:
            if long_flags["macd"] and indicators["macd"] < indicators["macd_signal"]:
                long_flags["macd"] = False
            if short_flags["macd"] and indicators["macd"] > indicators["macd_signal"]:
                short_flags["macd"] = False

        long_ready = (
            long_flags["ema"]
            and long_flags["rsi"]
            and long_flags["macd"]
            and atr_condition
            and time_condition
        )
        if long_ready and not long_signal_active:
            print(
                f"All LONG conditions met at price {latest_close:.2f}. "
                f"ENTRY: BUY. STOPLOSS: {long_stoploss:.2f}"
            )
            if telegram_enabled:
                alert_message = (
                    f"[{timestamp_str}] LONG signal for {instrument} ({exchange}, {interval_minutes}m) "
                    f"entry {ltp_value:.2f}, stoploss {long_stoploss:.2f}, ATR {atr_value:.2f}."
                )
                dispatch_telegram_alert(alert_message, telegram_settings)
            long_signal_active = True
        elif not long_ready and long_signal_active:
            long_signal_active = False

        short_ready = (
            short_flags["ema"]
            and short_flags["rsi"]
            and short_flags["macd"]
            and atr_condition
            and time_condition
        )
        if short_ready and not short_signal_active:
            print(
                f"All SHORT conditions met at price {latest_close:.2f}. "
                f"ENTRY: SELL. STOPLOSS: {short_stoploss:.2f}"
            )
            if telegram_enabled:
                alert_message = (
                    f"[{timestamp_str}] SHORT signal for {instrument} ({exchange}, {interval_minutes}m) "
                    f"entry {ltp_value:.2f}, stoploss {short_stoploss:.2f}, ATR {atr_value:.2f}."
                )
                dispatch_telegram_alert(alert_message, telegram_settings)
            short_signal_active = True
        elif not short_ready and short_signal_active:
            short_signal_active = False

        status_notes = []
        if atr_condition:
            status_notes.append("ATR filter OK")
        if time_condition:
            status_notes.append("Within trading window")
        if long_ready:
            status_notes.append("Long setup ready")
        if short_ready:
            status_notes.append("Short setup ready")
        if long_signal_active:
            status_notes.append("Long signal active")
        if short_signal_active:
            status_notes.append("Short signal active")
        if not status_notes:
            status_notes.append("Monitoring conditions")

        excel_publisher.publish(
            {
                "timestamp": timestamp_str,
                "instrument": instrument,
                "exchange": exchange,
                "interval_minutes": interval_minutes,
                "last_close": latest_close,
                "ltp": ltp_value,
                "ema_20": indicators["ema_20"],
                "ema_50": indicators["ema_50"],
                "rsi_14": indicators["rsi"],
                "macd": indicators["macd"],
                "macd_signal": indicators["macd_signal"],
                "atr": atr_value,
                "atr_threshold": atr_threshold,
                "atr_ok": atr_condition,
                "time_ok": time_condition,
                "long_ready": long_ready,
                "short_ready": short_ready,
                "long_signal_active": long_signal_active,
                "short_signal_active": short_signal_active,
                "long_stoploss": long_stoploss,
                "short_stoploss": short_stoploss,
                "status_message": " | ".join(status_notes),
            }
        )

        print(ltp[instrument])
        print("EMA 20:", indicators["ema_20"])
        print("EMA 50:", indicators["ema_50"])
        print("RSI 14:", indicators["rsi"])
        print("MACD:", indicators["macd"], "Signal:", indicators["macd_signal"])
        print("ATR:", atr_value)


if __name__ == "__main__":
    monitor_strategy()
