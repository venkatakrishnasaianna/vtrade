# EMA + RSI + MACD + ATR Strategy Toolkit

This repository contains the Excel template and supporting assets for building an EMA/RSI/MACD/ATR driven trading workflow. Use the workbook as the command centre for watchlists, indicator calculations, and automation hooks such as Telegram bots or market-feed bridges.

## Repository Structure
```
vtrade/
├── README.md
└── strategy_EMA_RSI_MACD_ATR/
    ├── Book.xlsx
    ├── README.md
    └── Dependencies/
        └── .gitkeep
```

- `Book.xlsx` hosts the `LTP` worksheet where you populate instrument symbols and exchanges.
- `Dependencies/` stores dated instrument master files you fetch from Dhan (or any broker of choice).
- `strategy_EMA_RSI_MACD_ATR/README.md` dives into workbook operations, automation ideas, and credential requirements.

## Environment Configuration
Create a `.env` file in the repository root to centralise credentials required by your data-collection or automation scripts:
```env
CLIENT_CODE=your_dhan_client_code
TOKEN_ID=your_dhan_token_id
TELEGRAM_BOT_TOKEN=bot_token_for_alerts
TELEGRAM_CHAT_ID=recipient_chat_id
```
- `CLIENT_CODE` / `TOKEN_ID` – used when you connect to Dhan MarketFeed or REST APIs.
- `TELEGRAM_BOT_TOKEN` / `TELEGRAM_CHAT_ID` – required if you trigger alerts through a Telegram bot.

## Getting Started
1. Duplicate `Book.xlsx` if you want a fresh copy per strategy or environment.
2. Maintain the instrument universe in the `LTP` sheet (Columns `A` and `B`).
3. Keep the `Dependencies/` folder populated with the latest instrument master file named `all_instrument YYYY-MM-DD.csv` so downstream scripts stay in sync.
4. Build or plug in your own data ingestion layer (Python, Node, etc.) to push ticks into Excel or to persist the data externally.
5. Configure Telegram alerts once your indicator logic emits actionable signals.

## Next Steps
- Connect a Python script that reads `.env`, pulls live ticks, and writes into Excel via `xlwings`.
- Use the Telegram credentials to push trade alerts, strategy status messages, or health pings.
- Extend the workbook with formulas/macros that calculate EMA, RSI, MACD, ATR, and any custom rules.

Happy trading and automating!
