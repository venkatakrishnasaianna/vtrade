# Strategy Toolkit Details

This folder contains the Excel workbook plus the Python scripts that orchestrate indicator calculations, Telegram alerts, and LTP polling.

## Files
- **Book.xlsx** – Workbook with the `Strategy Monitor` and `LTP` sheets.
- **main.py** – Full intraday strategy loop (EMA/RSI/MACD/ATR) that logs to Excel and can ping Telegram.
- **ltp.py** – Periodic LTP poller that updates the `LTP` sheet without using websockets.
- **Dependencies/** – Drop the latest instrument master here (the Tradehull client also writes its log files under this directory).

## Environment Variables
Set these in the project-level `.env` file:
```env
CLIENT_CODE=your_dhan_client_code
TOKEN_ID=your_dhan_token_id
TELEGRAM_BOT_TOKEN=bot_token_for_alerts
TELEGRAM_CHAT_ID=recipient_chat_id
LTP_REFRESH_SECONDS=5
```
- Telegram variables are optional but required when you want alerts.
- `LTP_REFRESH_SECONDS` controls the default interval for `ltp.py` when `--interval` is not supplied.

## Running `main.py`
```bash
python strategy_EMA_RSI_MACD_ATR/main.py
```
The script will:
1. Build indicator snapshots using Tradehull intraday candles.
2. Calculate EMA(20/50), RSI(14), MACD/Signal, and ATR-based risk filters.
3. Push the latest readings to the `Strategy Monitor` sheet in `Book.xlsx`.
4. Send Telegram alerts when all long or short conditions are satisfied.

## Running `ltp.py`
```bash
python strategy_EMA_RSI_MACD_ATR/ltp.py --interval 5
```
- Reads instrument names from the `LTP` sheet (columns `A` and `B`).
- Writes the last traded price and timestamp into columns `C` and `D`.
- Pass `--once` to fetch one snapshot and exit.

## Maintenance Tips
- Refresh the instrument master CSV in `Dependencies/` daily.
- Keep Excel open while the scripts run; `xlwings` needs the workbook active.
- Avoid committing `.env` or generated CSV/log files.

With these scripts and the workbook in place you can extend the automation flow with order routing, additional alerts, or historical storage.
