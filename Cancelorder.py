import os

import pandas as pd
import yfinance as yf


# -----------------------------
# SETTINGS
# -----------------------------
INPUT_FILE = os.path.join(os.environ["OneDrive"], "Positional_Trade.xlsx")
SHEET_NAME = "CancelOrder"
EMA_PERIOD = 10


def check_stock(stock, bro_level):
    """Print every stock's latest close price.
    Also print a signal when close is below both BRO and daily EMA.
    """

    try:
        data = yf.download(
            stock,
            period="3mo",
            interval="1d",
            auto_adjust=False,
            progress=False,
        )
    except Exception:
        return

    if data.empty or len(data) < EMA_PERIOD:
        return

    # yfinance may return a MultiIndex column structure,
    # even for one ticker.
    close_series = data["Close"]

    if isinstance(close_series, pd.DataFrame):
        close_series = close_series.iloc[:, 0]

    close_price = float(close_series.iloc[-1])

    daily_ema = float(
        close_series.ewm(
            span=EMA_PERIOD,
            adjust=False
        ).mean().iloc[-1]
    )

    # -----------------------------
    # PRINT EVERY STOCK
    # -----------------------------
    print(
        f"{stock} | Close: {close_price:.2f}"
    )

    # -----------------------------
    # EXISTING CONDITION
    # -----------------------------
    if close_price < bro_level and close_price < daily_ema:
        print(
            f"✅ SIGNAL | {stock} | "
            f"Close: {close_price:.2f} | "
            f"BRO: {bro_level:.2f} | "
            f"{EMA_PERIOD}-day EMA: {daily_ema:.2f}"
        )


def run_from_excel():
    """Read WeeklyBreakout and check every listed NSE stock."""

    df = pd.read_excel(
        INPUT_FILE,
        sheet_name=SHEET_NAME
    )

    for _, row in df.iterrows():

        stock = row.get("Stock")
        bro_level = pd.to_numeric(
            row.get("BRO LEVEL"),
            errors="coerce"
        )

        if pd.isna(stock) or pd.isna(bro_level):
            continue

        stock = str(stock).strip().upper()

        if not stock.endswith(".NS"):
            stock = f"{stock}.NS"

        check_stock(
            stock,
            float(bro_level)
        )


if __name__ == "__main__":
    run_from_excel()