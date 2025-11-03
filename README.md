# EMA + RSI + MACD + ATR Strategy Toolkit

A compact toolkit for monitoring intraday signals with Dhan via the Tradehull wrapper. The repo now bundles the production-ready scripts from `test_strategy`, the Excel workbook, and documentation covering environment variables (including the Telegram bot credentials).

## Repository Layout
```
vtrade/
├── README.md
└── strategy_EMA_RSI_MACD_ATR/
    ├── Book.xlsx
    ├── README.md
    ├── Dependencies/
    │   └── .gitkeep
    ├── ltp.py
    └── main.py
```

- `main.py` – end-to-end strategy monitor that fetches intraday OHLC data, calculates EMA/RSI/MACD/ATR, writes a status snapshot into Excel, and optionally pushes Telegram alerts when a setup aligns.
- `ltp.py` – lightweight poller that reads your watchlist from the `LTP` sheet and refreshes last traded prices on a schedule (no websocket dependency).
- `Book.xlsx` – Excel front-end that houses both the `Strategy Monitor` sheet (for `main.py`) and the `LTP` sheet (for `ltp.py`).

## Python Requirements
Install the dependencies into your virtual environment:
```bash
pip install Dhan-Tradehull xlwings pandas talib-binary python-dotenv
```
> `talib` wheels differ by platform; `talib-binary` works on Windows. Pick the distribution that matches your OS.

## Environment Configuration
Store sensitive credentials in a `.env` file located beside this README:
```env
CLIENT_CODE=your_dhan_client_code
TOKEN_ID=your_dhan_token_id
TELEGRAM_BOT_TOKEN=bot_token_for_alerts
TELEGRAM_CHAT_ID=recipient_chat_id
LTP_REFRESH_SECONDS=5
```
- `CLIENT_CODE` / `TOKEN_ID` – mandatory for authenticating Tradehull.
- `TELEGRAM_BOT_TOKEN` / `TELEGRAM_CHAT_ID` – required for Telegram notifications sent by `main.py`.
- `LTP_REFRESH_SECONDS` – optional default refresh interval for `ltp.py`.

## Running The Tools
1. Update `strategy_EMA_RSI_MACD_ATR/Book.xlsx`:
   - Sheet `Strategy Monitor`: configure instrument, exchange, interval, thresholds as needed by `main.py`.
   - Sheet `LTP`: list symbols in column `A` and exchanges in column `B` for the LTP poller.
2. Launch the strategy monitor:
   ```bash
   python strategy_EMA_RSI_MACD_ATR/main.py
   ```
3. (Optional) Start the LTP poller in another terminal:
   ```bash
   python strategy_EMA_RSI_MACD_ATR/ltp.py --interval 5
   ```
   Add `--once` to fetch a single snapshot and exit.

## Telegram Alerts
`main.py` pings the Telegram Bot API when a long/short setup is confirmed. Ensure the bot has access to the target chat and that the credentials in `.env` are valid. Alerts contain the instrument, direction, entry price, stop-loss, and ATR context.

## Extending
- Hook additional messaging channels or order handlers into the strategy loop in `main.py`.
- Expand `ltp.py` with persistence, logging, or broker-specific enrichments.
- Maintain `Dependencies/` with the latest instrument master so Tradehull can resolve tokens.

Happy trading!
