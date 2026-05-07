# Python Tonghuashun Monitor Dashboard

Public portfolio version of a PyQt desktop dashboard for monitoring Tonghuashun fund and stock data.

## What This Project Demonstrates

- Desktop dashboard delivery with PyQt
- Multi-endpoint market data polling and aggregation
- Monitoring-oriented UI for a curated watchlist
- External proxy integration and upstream request orchestration

## Scope

This sanitized copy preserves the representative UI and data-fetching structure for:

- Fund detail and estimate retrieval
- Stock real-time metric collection
- Watchlist-driven desktop monitoring workflows
- Export-oriented dashboard usage

## Stack

- Python 3
- PyQt5
- Requests

## Public Repo Notes

- Private proxy provider credentials and saved proxy IPs were removed.
- Dynamic request header tokens now use environment variables.
- The watchlist config in `conf/cfg.ini` is now a safe sample.

## Environment Variables

- `TONGHUASHUN_PROXY_PROVIDER_URL`
- `TONGHUASHUN_HEXIN_V_REALTIME`
- `TONGHUASHUN_HEXIN_V_HISTORY`

## Run Notes

1. Install dependencies from `requirements.txt`.
2. Update `conf/cfg.ini` with your own watchlist codes.
3. Provide your own proxy/header values through environment variables if needed.
4. Start the app with `python 同花顺主程序.py`.


## Screenshots

![dashboard](assets/screenshots/dashboard.png)
![exportresult](assets/screenshots/exportresult.png)
