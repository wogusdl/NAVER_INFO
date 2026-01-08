from datetime import datetime, timedelta
import pandas as pd
from pykrx import stock

TARGET_DATE = "20250107"   # YYYYMMDD
THRESHOLD = 15.0           # percent


def previous_trading_day(date_str: str, market: str) -> str:
    """
    Find the previous trading day by stepping back until
    KRX returns non-empty OHLCV data for that market.
    (Works even if you don't know holidays.)
    """
    d = datetime.strptime(date_str, "%Y%m%d")
    while True:
        d -= timedelta(days=1)
        prev = d.strftime("%Y%m%d")
        df = stock.get_market_ohlcv_by_ticker(prev, market=market)
        if df is not None and len(df) > 0:
            return prev


def get_gainers_over_threshold(date_str: str, market: str, threshold: float) -> pd.DataFrame:
    prev = previous_trading_day(date_str, market)

    today = stock.get_market_ohlcv_by_ticker(date_str, market=market)
    yesterday = stock.get_market_ohlcv_by_ticker(prev, market=market)

    if today is None or len(today) == 0:
        raise ValueError(f"No data returned for {market} on {date_str} (maybe non-trading day).")

    # Align by ticker
    merged = today[["종가", "거래대금"]].join(
        yesterday[["종가"]].rename(columns={"종가": "전일종가"}),
        how="inner"
    )

    merged["등락률(%)"] = (merged["종가"] / merged["전일종가"] - 1.0) * 100.0
    merged["거래대금(억)"] = merged["거래대금"] / 1e8  # Won -> 100 million Won (억)

    gainers = merged[merged["등락률(%)"] >= threshold].copy()
    gainers.sort_values("등락률(%)", ascending=False, inplace=True)

    # Add stock names
    gainers["종목명"] = [stock.get_market_]()
