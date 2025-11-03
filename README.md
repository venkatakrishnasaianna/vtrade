# EMA + RSI + MACD + ATR Strategy Toolkit

This repository hosts the resources required to stream live market data from Dhan, visualise it in Excel, and prepare signals for an EMA/RSI/MACD/ATR based trading workflow. The current version focuses on delivering a reliable market-feed bridge so that the quantitative logic can be implemented in Excel or an external engine of your choice.

## What You Get
- **Live Quotes via Dhan MarketFeed** – `Dhan_websocket.py` subscribes to your watchlist and streams last traded price (LTP), OHLC, volumes, and average price directly into Excel.
- **Excel Template** – `Book.xlsx` contains the `LTP` worksheet where instruments, exchanges, and live data are managed.
- **Automatic Instrument Master Sync** – The script keeps a dated copy of Dhan's instrument master in the `Dependencies/` folder and removes outdated files daily.

## Project Layout
```
vtrade/
├── README.md                ← Project documentation (this file)
└── strategy_EMA_RSI_MACD_ATR/
    ├── Book.xlsx            ← Excel workbook with the LTP sheet
    ├── Dhan_websocket.py    ← Live market data bridge
    └── Dependencies/        ← Place the latest instrument master here (auto-populated)
```

## Prerequisites
- Python 3.9+
- Excel desktop application (required by `xlwings`)
- Dhan account with API access and credentials for **Client Code** and **Token ID**

### Python Packages
Install the required packages:
```bash
pip install dhanhq xlwings pandas python-dotenv
```

## Configuration
1. Create a `.env` file in the repository root (next to `README.md`) with your Dhan credentials:
   ```env
   CLIENT_CODE=your_dhan_client_code
   TOKEN_ID=your_token_id
   ```
2. Open `strategy_EMA_RSI_MACD_ATR/Book.xlsx` and locate the `LTP` sheet.
3. Populate column `A` (`Script Name`) and column `B` (`Exchange`) with the instruments you want to monitor. Supported exchange keys include `NSE`, `BSE`, `NFO`, `BFO`, `MCX`, `CUR`, `NSE_IDX`, and `BSE_IDX`.

## Running the Feed
```bash
python strategy_EMA_RSI_MACD_ATR/Dhan_websocket.py
```

The script will:
- Download the latest instrument master if not found for the current date.
- Subscribe to the instruments defined in the Excel sheet.
- Start streaming tick data and keep Excel updated in real time.
- Auto-reconnect whenever you change the watchlist inside Excel.

## Data Columns Pushed to Excel
The feed writes the following fields to each instrument row:
- Last traded price (`LTP`)
- Average traded price (`avg_price`)
- Total traded volume (`volume`)
- Total sell quantity (`total_sell_quantity`)
- Day open, close, high, and low (`open`, `close`, `high`, `low`)

## Extending With Technical Signals
While this repository does not yet implement the EMA/RSI/MACD/ATR calculations, the live data is structured so you can:
- Build formulas directly in Excel referencing the streaming cells.
- Export the live sheet as a CSV for ingestion into a dedicated strategy engine.
- Connect additional Python scripts that read the Excel workbook (via `xlwings` or `openpyxl`) to compute signals, place orders, or backtest.

## Operational Notes
- Ensure Excel stays open; `xlwings` requires the workbook to remain active.
- The script reconnects automatically if the watchlist changes, but network interruptions may require a manual restart.
- The `Dependencies/` folder is managed by the script—avoid manual edits except to place pre-downloaded instrument masters if needed.

## Troubleshooting
- **`KeyError` when loading instruments**: Confirm the script names and exchange codes in Excel match Dhan's nomenclature.
- **No data arriving**: Verify that `CLIENT_CODE` and `TOKEN_ID` are valid and that the Dhan websocket API is enabled for your account.
- **Excel not updating**: Make sure macros are enabled and that the Python process has permission to control Excel (Windows prompts may need confirmation).

Happy trading!
