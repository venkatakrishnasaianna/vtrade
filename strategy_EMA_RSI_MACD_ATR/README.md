# Strategy Workbook Guide

This folder bundles the workbook and support files for running an EMA/RSI/MACD/ATR strategy.

## Contents
- **Book.xlsx** – Core workbook with the `LTP` sheet for instruments and indicator calculations.
- **Dependencies/** – Attach the latest Dhan instrument master as `all_instrument YYYY-MM-DD.csv`. The placeholder `.gitkeep` keeps the folder under version control.

## Preparing Your Environment
1. Create a `.env` file in the repository root if you have not already done so:
   ```env
   CLIENT_CODE=your_dhan_client_code
   TOKEN_ID=your_dhan_token_id
   TELEGRAM_BOT_TOKEN=bot_token_for_alerts
   TELEGRAM_CHAT_ID=recipient_chat_id
   ```
2. Install the tools you plan to use for data ingestion (for example `pip install dhanhq xlwings pandas python-dotenv`).
3. Ensure the Excel desktop application is available because `xlwings` requires it for automation.

## Using the Workbook
1. Open `Book.xlsx` and navigate to the `LTP` worksheet.
2. List the securities you want to track in column `A` (`Script Name`).
3. Specify the corresponding exchange in column `B` (`Exchange`). Use broker-recognised codes such as `NSE`, `BSE`, `NFO`, `MCX`, `CUR`, `NSE_IDX`, `BSE_IDX`.
4. Connect your market data script or service to push real-time ticks into the sheet (through `xlwings`, Excel macros, or any other bridge).
5. Build formulas or macros to compute EMA, RSI, MACD, ATR, and trigger alerts.

## Automation Ideas
- **Market Data Bridge** – Point a Python service at this workbook to refresh LTP, OHLC, and volume columns.
- **Telegram Alerts** – Use `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID` from the `.env` file to notify trades, risk events, or health checks directly from your automation layer.
- **Data Archival** – Export snapshots or append rows to an external database for back-testing.

## Maintenance Tips
- Refresh the instrument master in `Dependencies/` daily so lookups remain accurate.
- Store credentials only in `.env`; do not check them into source control.
- Version your workbook periodically to capture formula or layout changes.

Feel free to adapt the structure to match your brokerage, data provider, or messaging stack.
