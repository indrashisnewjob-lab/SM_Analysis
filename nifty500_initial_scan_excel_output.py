
"""
Nifty 500 Initial + Historical Red Candle Breakout Scanner

STAGE 1:
1. Daily Close > EMA 50
2. Daily Close > EMA 100
3. Daily Close > EMA 200 (ONLY IF AVAILABLE)
4. Daily RSI(14) > 59
5. Daily Volume > EMA(Volume, 50) * 2

If EMA 200 is unavailable, only EMA 50 and EMA 100
conditions are checked.

STAGE 2:
6. Exclude the latest candle.
7. Sort all historical candles by High (descending).
8. Select the highest-High RED candle (Close < Open).
9. Selected red candle must be at least 7 calendar months old.
10. Latest candle High must break the selected red candle High.

EXCEL RULES:
1. Add new stocks to WeeklyBreakout.
2. Skip stocks already present in WeeklyBreakout.
3. Skip stocks already present in Execution.
4. Never update existing BRO LEVEL values.

Install:
py -m pip install yfinance pandas requests openpyxl
"""

from __future__ import annotations

import os
import sys
import time
from io import StringIO

import pandas as pd
import requests
import yfinance as yf
from openpyxl import load_workbook


# ==========================================
# CONFIGURATION
# ==========================================

NIFTY_500_URL = (
    "https://www.niftyindices.com/IndexConstituent/ind_nifty500list.csv"
)

INPUT_FILE = os.path.join(
    os.environ["OneDrive"],
    "Positional_Trade.xlsx"
)

SHEET_NAME = "WeeklyBreakout"
EXECUTION_SHEET_NAME = "Execution"

HISTORY_PERIOD = "max"
BATCH_SIZE = 50

RSI_MIN = 59
VOLUME_EMA_MULTIPLIER = 2

MIN_LIFETIME_HIGH_AGE_MONTHS = 7

MINIMUM_CANDLES = 101


# ==========================================
# DOWNLOAD NIFTY 500 SYMBOLS
# ==========================================

def get_nifty500_symbols() -> list[str]:

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
        ),
        "Accept": "text/csv,*/*",
        "Referer": "https://www.niftyindices.com/",
    }

    response = requests.get(
        NIFTY_500_URL,
        headers=headers,
        timeout=30
    )

    response.raise_for_status()

    constituents = pd.read_csv(
        StringIO(response.text),
        engine="python"
    )

    symbol_column = next(
        (
            column
            for column in constituents.columns
            if str(column).strip().lower() == "symbol"
        ),
        None
    )

    if symbol_column is None:
        raise ValueError(
            "Could not find the Symbol column."
        )

    symbols = (
        constituents[symbol_column]
        .dropna()
        .astype(str)
        .str.strip()
        .loc[lambda values: values.ne("")]
        .drop_duplicates()
        .tolist()
    )

    if not symbols:
        raise ValueError(
            "Nifty 500 constituent list is empty."
        )

    return [
        f"{symbol}.NS"
        for symbol in symbols
    ]


# ==========================================
# EXTRACT STOCK DATA
# ==========================================

def extract_symbol_frame(
    downloaded: pd.DataFrame,
    ticker: str,
    requested_tickers: list[str]
) -> pd.DataFrame | None:

    if downloaded is None or downloaded.empty:
        return None

    if not isinstance(downloaded.columns, pd.MultiIndex):

        frame = downloaded.copy()

    else:

        frame = None

        for level in range(downloaded.columns.nlevels):

            if ticker in downloaded.columns.get_level_values(level):

                frame = downloaded.xs(
                    ticker,
                    axis=1,
                    level=level
                ).copy()

                break

        if frame is None and len(requested_tickers) == 1:
            frame = downloaded.copy()

    if frame is None:
        return None

    required = [
        "Open",
        "High",
        "Low",
        "Close",
        "Volume"
    ]

    if not set(required).issubset(set(frame.columns)):
        return None

    frame = frame[required].copy()

    for column in required:

        frame[column] = pd.to_numeric(
            frame[column],
            errors="coerce"
        )

    frame = frame.dropna(subset=required)

    frame = frame[
        ~frame.index.duplicated(keep="last")
    ]

    frame = frame.sort_index()

    return frame if not frame.empty else None


# ==========================================
# RSI CALCULATION
# ==========================================

def calculate_rsi(
    close: pd.Series,
    period: int = 14
) -> pd.Series:

    change = close.diff()

    gain = change.clip(lower=0)
    loss = -change.clip(upper=0)

    average_gain = gain.ewm(
        alpha=1 / period,
        adjust=False,
        min_periods=period
    ).mean()

    average_loss = loss.ewm(
        alpha=1 / period,
        adjust=False,
        min_periods=period
    ).mean()

    rs = average_gain.div(
        average_loss.where(average_loss != 0)
    )

    rsi = 100 - (100 / (1 + rs))

    rsi = rsi.mask(
        (average_loss == 0) & (average_gain > 0),
        100
    )

    rsi = rsi.mask(
        (average_gain == 0) & (average_loss > 0),
        0
    )

    rsi = rsi.mask(
        (average_gain == 0) & (average_loss == 0),
        50
    )

    return rsi


# ==========================================
# FIND HIGHEST-HIGH HISTORICAL RED CANDLE
# ==========================================

def find_lifetime_red_candle(
    frame: pd.DataFrame,
    latest_position: int
) -> dict | None:

    """
    1. Exclude today's/latest candle.
    2. Sort all historical candles by High, descending.
    3. Find the first RED candle in that ranking.
    4. Return its High as the BRO level.

    A red candle means Close < Open.
    """

    # Completely exclude the latest candle.
    historical_frame = frame.iloc[:latest_position].copy()

    if historical_frame.empty:
        return None

    # Sort every historical candle by High,
    # from highest to lowest.
    sorted_candles = historical_frame.sort_values(
        by="High",
        ascending=False,
        kind="stable"
    )

    # From the ranked candles, select red candles.
    red_candles = sorted_candles[
        sorted_candles["Close"] < sorted_candles["Open"]
    ]

    if red_candles.empty:
        return None

    # First red candle in descending High order.
    bro_candle = red_candles.iloc[0]

    bro_date = pd.Timestamp(red_candles.index[0])

    return {
        "BRO_LEVEL": float(bro_candle["High"]),
        "BRO_DATE": bro_date,
        "BRO_OPEN": float(bro_candle["Open"]),
        "BRO_CLOSE": float(bro_candle["Close"])
    }


# ==========================================
# EVALUATE STOCK
# ==========================================

def evaluate_stock(
    ticker: str,
    frame: pd.DataFrame
) -> dict | None:

    """
    Apply Stage 1 and Stage 2 conditions.

    EMA 200 is optional.
    EMA 50 and EMA 100 are mandatory.
    """

    if len(frame) < MINIMUM_CANDLES:
        return None

    close = frame["Close"]
    volume = frame["Volume"]
    high = frame["High"]

    # --------------------------------------
    # EMA CALCULATION
    # --------------------------------------

    ema_50 = close.ewm(
        span=50,
        adjust=False,
        min_periods=50
    ).mean()

    ema_100 = close.ewm(
        span=100,
        adjust=False,
        min_periods=100
    ).mean()

    ema_200 = close.ewm(
        span=200,
        adjust=False,
        min_periods=200
    ).mean()

    # --------------------------------------
    # OTHER INDICATORS
    # --------------------------------------

    rsi_14 = calculate_rsi(close, 14)

    volume_ema_50 = volume.ewm(
        span=50,
        adjust=False,
        min_periods=50
    ).mean()

    # --------------------------------------
    # LATEST COMPLETED CANDLE
    # --------------------------------------

    latest_position = len(frame) - 1

    latest_date = pd.Timestamp(
        frame.index[latest_position]
    )

    latest_close = float(
        close.iloc[latest_position]
    )

    latest_high = float(
        high.iloc[latest_position]
    )

    latest_volume = float(
        volume.iloc[latest_position]
    )

    latest_rsi = rsi_14.iloc[latest_position]

    latest_ema_50 = ema_50.iloc[latest_position]

    latest_ema_100 = ema_100.iloc[latest_position]

    latest_ema_200 = ema_200.iloc[latest_position]

    latest_volume_ema = volume_ema_50.iloc[latest_position]

    # Required indicators must be available.
    if (
        pd.isna(latest_rsi)
        or pd.isna(latest_ema_50)
        or pd.isna(latest_ema_100)
        or pd.isna(latest_volume_ema)
    ):
        return None

    # --------------------------------------
    # FIND HISTORICAL RED CANDLE FOR BRO
    # --------------------------------------

    bro_info = find_lifetime_red_candle(
        frame,
        latest_position
    )

    if bro_info is None:
        return None

    previous_lifetime_high = bro_info["BRO_LEVEL"]

    previous_high_date = bro_info["BRO_DATE"]

    # --------------------------------------
    # STAGE 1: EMA CONDITIONS
    # --------------------------------------

    ema_conditions = [

        # EMA 50 mandatory
        latest_close > float(latest_ema_50),

        # EMA 100 mandatory
        latest_close > float(latest_ema_100)

    ]

    # EMA 200 optional.
    if pd.notna(latest_ema_200):

        ema_conditions.append(
            latest_close > float(latest_ema_200)
        )

        ema_200_status = "AVAILABLE"

    else:

        ema_200_status = "NOT AVAILABLE - SKIPPED"

    # --------------------------------------
    # REMAINING STAGE 1 CONDITIONS
    # --------------------------------------

    stage1_conditions = (

        *ema_conditions,

        float(latest_rsi) > RSI_MIN,

        latest_volume >
        float(latest_volume_ema) * VOLUME_EMA_MULTIPLIER

    )

    if not all(stage1_conditions):
        return None

    # --------------------------------------
    # STAGE 1 PASS
    # --------------------------------------

    print(
        f"STAGE 1 PASS | {ticker.removesuffix('.NS')} | "
        f"EMA 200: {ema_200_status} | "
        f"Selected Red Candle High: "
        f"{previous_lifetime_high:.2f} | "
        f"Date: {previous_high_date.strftime('%Y-%m-%d')}"
    )

    # --------------------------------------
    # STAGE 2: RED CANDLE AGE
    # --------------------------------------

    age_cutoff = latest_date - pd.DateOffset(
        months=MIN_LIFETIME_HIGH_AGE_MONTHS
    )

    if previous_high_date > age_cutoff:
        return None

    # --------------------------------------
    # STAGE 2: BREAKOUT CONDITION
    # --------------------------------------

    if latest_high <= previous_lifetime_high:
        return None

    # --------------------------------------
    # STOCK PASSED ALL CONDITIONS
    # --------------------------------------

    return {

        "Symbol": ticker.removesuffix(".NS"),

        "Date": latest_date.strftime("%Y-%m-%d"),

        "Close": round(latest_close, 2),

        "EMA_200": (
            round(float(latest_ema_200), 2)
            if pd.notna(latest_ema_200)
            else None
        ),

        "EMA_100": round(float(latest_ema_100), 2),

        "EMA_50": round(float(latest_ema_50), 2),

        "RSI_14": round(float(latest_rsi), 2),

        "Volume": int(latest_volume),

        "Volume_EMA_50": round(
            float(latest_volume_ema), 2
        ),

        "Volume_vs_EMA50": round(
            latest_volume / float(latest_volume_ema), 2
        ),

        "Previous_Lifetime_High": round(
            previous_lifetime_high, 2
        ),

        "Previous_Lifetime_High_Date":
            previous_high_date.strftime("%Y-%m-%d"),

        "Today_High": round(latest_high, 2)

    }


# ==========================================
# UPDATE EXCEL
# ==========================================

def write_matches_to_excel(
    matches: list[dict]
) -> None:

    """
    Add new stocks to WeeklyBreakout.

    Skip stocks already present in:
    1. WeeklyBreakout
    2. Execution

    Existing BRO LEVEL values are never updated.
    """

    if not matches:
        return

    if not os.path.isfile(INPUT_FILE):

        print(
            f"ERROR: Excel file not found: {INPUT_FILE}"
        )

        return

    workbook = None

    try:

        workbook = load_workbook(INPUT_FILE)

        for required_sheet in (
            SHEET_NAME,
            EXECUTION_SHEET_NAME
        ):

            if required_sheet not in workbook.sheetnames:

                print(
                    f"ERROR: '{required_sheet}' sheet not found."
                )

                return

        weekly_sheet = workbook[SHEET_NAME]

        execution_sheet = workbook[EXECUTION_SHEET_NAME]

        # --------------------------------------
        # GET COLUMN HEADERS
        # --------------------------------------

        def get_headers(sheet):

            headers = {}

            for cell in sheet[1]:

                if cell.value is not None:

                    headers[
                        str(cell.value).strip().upper()
                    ] = cell.column

            return headers

        weekly_headers = get_headers(weekly_sheet)

        execution_headers = get_headers(execution_sheet)

        if (
            "STOCK" not in weekly_headers
            or "BRO LEVEL" not in weekly_headers
        ):

            print(
                "ERROR: WeeklyBreakout must contain "
                "'Stock' and 'BRO LEVEL' headers."
            )

            return

        if "STOCK" not in execution_headers:

            print(
                "ERROR: Stock column not found in Execution."
            )

            return

        weekly_stock_col = weekly_headers["STOCK"]

        weekly_bro_col = weekly_headers["BRO LEVEL"]

        execution_stock_col = execution_headers["STOCK"]

        # --------------------------------------
        # READ EXISTING STOCK NAMES
        # --------------------------------------

        def read_stock_names(sheet, stock_col):

            names = set()

            for row_number in range(
                2,
                sheet.max_row + 1
            ):

                value = sheet.cell(
                    row=row_number,
                    column=stock_col
                ).value

                if value is not None:

                    name = (
                        str(value)
                        .strip()
                        .upper()
                        .replace(".NS", "")
                    )

                    if name:
                        names.add(name)

            return names

        weekly_stocks = read_stock_names(
            weekly_sheet,
            weekly_stock_col
        )

        execution_stocks = read_stock_names(
            execution_sheet,
            execution_stock_col
        )

        # --------------------------------------
        # ADD NEW MATCHES
        # --------------------------------------

        added = 0

        skipped_weekly = 0

        skipped_execution = 0

        for item in matches:

            stock = (
                str(item["Symbol"])
                .strip()
                .upper()
                .replace(".NS", "")
            )

            previous_high = float(
                item["Previous_Lifetime_High"]
            )

            # First check WeeklyBreakout.
            if stock in weekly_stocks:

                print(
                    f"SKIPPED | {stock} already exists "
                    f"in WeeklyBreakout. "
                    f"Existing BRO LEVEL left unchanged."
                )

                skipped_weekly += 1

                continue

            # Then check Execution.
            if stock in execution_stocks:

                print(
                    f"SKIPPED | {stock} already exists "
                    f"in Execution."
                )

                skipped_execution += 1

                continue

            # Add new stock.
            new_row = weekly_sheet.max_row + 1

            weekly_sheet.cell(
                row=new_row,
                column=weekly_stock_col,
                value=stock
            )

            weekly_sheet.cell(
                row=new_row,
                column=weekly_bro_col,
                value=previous_high
            )

            weekly_stocks.add(stock)

            added += 1

            print(
                f"ADDED to WeeklyBreakout | {stock} | "
                f"BRO LEVEL: {previous_high:.2f}"
            )

        # --------------------------------------
        # SAVE EXCEL
        # --------------------------------------

        if added:

            workbook.save(INPUT_FILE)

        else:

            print(
                "No new rows to add. Excel was not modified."
            )

        print("\n========== EXCEL RESULT ==========")

        print(f"Added: {added}")

        print(
            f"Already in WeeklyBreakout: {skipped_weekly}"
        )

        print(
            f"Already in Execution: {skipped_execution}"
        )

    except PermissionError:

        print(
            "ERROR: Could not save Excel file. "
            "Please close Positional_Trade.xlsx "
            "and run again."
        )

    except Exception as exc:

        print(
            f"ERROR updating Excel: {exc}"
        )

    finally:

        if workbook is not None:
            workbook.close()


# ==========================================
# MAIN PROGRAM
# ==========================================

def main():

    print(
        "Downloading current Nifty 500 constituent list..."
    )

    try:

        tickers = get_nifty500_symbols()

    except Exception as exc:

        print(
            f"Unable to download Nifty 500 list: {exc}"
        )

        sys.exit(1)

    print(
        f"Found {len(tickers)} Nifty 500 symbols."
    )

    print(
        "Downloading maximum available daily history."
    )

    print(
        "EMA 200 is optional when unavailable."
    )

    print(
        "Applying Stage 1 and Stage 2 conditions."
    )

    matches = []

    failed = []

    # --------------------------------------
    # BATCH DOWNLOAD
    # --------------------------------------

    for start in range(
        0,
        len(tickers),
        BATCH_SIZE
    ):

        batch = tickers[
            start:start + BATCH_SIZE
        ]

        batch_number = (
            start // BATCH_SIZE + 1
        )

        print(
            f"\nDownloading batch {batch_number} "
            f"({len(batch)} symbols)..."
        )

        try:

            data = yf.download(

                tickers=batch,

                period=HISTORY_PERIOD,

                interval="1d",

                group_by="ticker",

                auto_adjust=False,

                actions=False,

                threads=True,

                progress=False

            )

        except Exception as exc:

            print(
                f"Batch download error: {exc}"
            )

            failed.extend(batch)

            continue

        # --------------------------------------
        # PROCESS EACH STOCK
        # --------------------------------------

        for ticker in batch:

            frame = extract_symbol_frame(
                data,
                ticker,
                batch
            )

            if frame is None or frame.empty:

                failed.append(ticker)

                continue

            try:

                result = evaluate_stock(
                    ticker,
                    frame
                )

                if result:

                    matches.append(result)

                    print(
                        f"PASS: {result['Symbol']} | "
                        f"Selected Red Candle High: "
                        f"{result['Previous_Lifetime_High']:.2f} | "
                        f"Red Candle Date: "
                        f"{result['Previous_Lifetime_High_Date']} | "
                        f"Today's High: "
                        f"{result['Today_High']:.2f} | "
                        f"EMA 200: "
                        f"{result['EMA_200']}"
                    )

            except Exception as exc:

                print(
                    f"Could not process {ticker}: {exc}"
                )

                failed.append(ticker)

        time.sleep(1)

    # --------------------------------------
    # SCAN COMPLETE
    # --------------------------------------

    print(
        "\n========== SCAN COMPLETE =========="
    )

    print(
        f"Stocks passing all conditions: {len(matches)}"
    )

    if matches:

        print(
            ", ".join(
                item["Symbol"]
                for item in matches
            )
        )

        write_matches_to_excel(matches)

    else:

        print(
            "No stocks passed all conditions. "
            "Excel was not modified."
        )

    if failed:

        print(
            f"Symbols with download/processing issues: "
            f"{len(set(failed))}"
        )


# ==========================================
# RUN
# ==========================================

if __name__ == "__main__":

    main()
