import os
import io
import time
from datetime import datetime, timedelta

import pandas as pd
import requests
import yfinance as yf
from openpyxl import load_workbook


# =========================================================
# SETTINGS
# =========================================================

INPUT_FILE = os.path.join(
    os.environ["OneDrive"],
    "Positional_Trade.xlsx"
)

SHEET_NAME = "Execution"
CANCEL_SHEET_NAME = "CancelOrder"

PRICE_EMA_PERIOD = 10
EMA_50_PERIOD = 50
EMA_150_PERIOD = 150
LONG_EMA_PERIOD = 200
VOLUME_EMA_PERIOD = 50

RSI_PERIOD = 14
RSI_MIN = 59
RSI_MAX = 75

# Delivery condition:
# Today's delivery quantity must be MORE THAN 1.5 times
# the average delivery quantity of the prior 20 trading days.
DELIVERY_AVERAGE_DAYS = 20
DELIVERY_MULTIPLIER = 1.5

# NSE full bhavcopy + security deliverable data
NSE_DELIVERY_URL = (
    "https://nsearchives.nseindia.com/products/content/"
    "sec_bhavdata_full_{}.csv"
)

# How many calendar days to search backwards for NSE files.
# This needs to cover 20 prior trading days, weekends,
# and market holidays.
NSE_LOOKBACK_DAYS = 45

# Small delay between NSE requests.
NSE_REQUEST_DELAY = 1.0

# Request timeout in seconds.
NSE_TIMEOUT = 30


# =========================================================
# ANSI COLOR CODES
# =========================================================

RED = "\033[91m"
GREEN = "\033[92m"
YELLOW = "\033[93m"
RESET = "\033[0m"


# =========================================================
# GENERIC HELPERS
# =========================================================

def get_series(data, column_name):
    """Return a Series for a yfinance column in either layout."""
    series = data[column_name]

    if isinstance(series, pd.DataFrame):
        return series.iloc[:, 0]

    return series


def calculate_rsi(close_prices):
    """Calculate Wilder's RSI."""
    price_change = close_prices.diff()

    gains = price_change.clip(lower=0)
    losses = -price_change.clip(upper=0)

    average_gain = gains.ewm(
        alpha=1 / RSI_PERIOD,
        adjust=False,
        min_periods=RSI_PERIOD
    ).mean()

    average_loss = losses.ewm(
        alpha=1 / RSI_PERIOD,
        adjust=False,
        min_periods=RSI_PERIOD
    ).mean()

    relative_strength = average_gain / average_loss

    return 100 - (100 / (1 + relative_strength))


def clean_symbol(stock):
    """
    Convert:
        BAJFINANCE
        BAJFINANCE.NS
    into:
        BAJFINANCE
    """
    return (
        str(stock)
        .strip()
        .upper()
        .replace(".NS", "")
    )


# =========================================================
# NSE SESSION
# =========================================================

def create_nse_session():
    """
    Create a browser-like NSE session.

    NSE can reject direct automated requests, so we first
    visit the NSE homepage and then request the CSV archive.
    """

    session = requests.Session()

    session.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/140.0.0.0 Safari/537.36"
        ),
        "Accept": (
            "text/html,application/xhtml+xml,application/xml;"
            "q=0.9,image/avif,image/webp,*/*;q=0.8"
        ),
        "Accept-Language": "en-US,en;q=0.9",
        "Connection": "keep-alive",
        "Referer": "https://www.nseindia.com/",
    })

    try:
        response = session.get(
            "https://www.nseindia.com/",
            timeout=NSE_TIMEOUT
        )

        print(
            f"NSE homepage | HTTP {response.status_code}"
        )

    except requests.RequestException as e:
        print(
            f"⚠️ NSE homepage request failed: {e}"
        )

    time.sleep(NSE_REQUEST_DELAY)

    return session


# =========================================================
# DOWNLOAD ONE NSE DELIVERY FILE
# =========================================================

def download_delivery_file(session, trading_date):
    """
    Download NSE's full bhavcopy/security deliverable CSV
    for one date.

    Returns:
        DataFrame when successful
        None when unavailable
    """

    date_string = trading_date.strftime("%d%m%Y")

    url = NSE_DELIVERY_URL.format(date_string)

    headers = {
        "User-Agent": session.headers["User-Agent"],
        "Accept": "text/csv,text/plain,*/*",
        "Accept-Language": "en-US,en;q=0.9",
        "Referer": "https://www.nseindia.com/all-reports",
    }

    try:
        response = session.get(
            url,
            headers=headers,
            timeout=NSE_TIMEOUT
        )

        if response.status_code != 200:
            print(
                f"⚠️ NSE delivery file unavailable for "
                f"{trading_date} | HTTP {response.status_code}"
            )
            return None

        if len(response.content) < 1000:
            print(
                f"⚠️ NSE delivery file for {trading_date} "
                f"is unexpectedly small."
            )
            return None

        df = pd.read_csv(
            io.BytesIO(response.content)
        )

        # Remove accidental spaces from column names.
        df.columns = [
            str(column).strip().upper()
            for column in df.columns
        ]

        required_columns = {
            "SYMBOL",
            "SERIES",
            "DELIV_QTY"
        }

        missing_columns = (
            required_columns - set(df.columns)
        )

        if missing_columns:
            print(
                f"⚠️ NSE file {trading_date} is missing "
                f"columns: {missing_columns}"
            )
            return None

        print(
            f"✅ NSE delivery file downloaded | "
            f"{trading_date} | {len(df):,} rows"
        )

        return df

    except Exception as e:
        print(
            f"⚠️ Error downloading NSE delivery file "
            f"for {trading_date}: {e}"
        )
        return None


# =========================================================
# FIND LATEST NSE FILE AND PRIOR 20 TRADING-DAY FILES
# =========================================================

def load_delivery_data():
    """
    Download the latest available NSE full bhavcopy / security
    deliverable file and the prior 20 trading-day files.

    The files are downloaded ONCE per run, not once per stock.

    Returns:
        latest_date,
        latest_delivery_dict,
        delivery_history_data
    """

    print("\n" + "=" * 70)
    print("NSE DELIVERY DATA")
    print("=" * 70)

    session = create_nse_session()

    today = datetime.now().date()

    found_files = []

    required_file_count = DELIVERY_AVERAGE_DAYS + 1

    for days_back in range(NSE_LOOKBACK_DAYS + 1):

        if len(found_files) >= required_file_count:
            break

        check_date = today - timedelta(days=days_back)

        # Weekend: NSE equity market is closed.
        if check_date.weekday() >= 5:
            continue

        print(
            f"Checking NSE delivery file: {check_date}"
        )

        df = download_delivery_file(
            session,
            check_date
        )

        if df is not None:
            found_files.append(
                (check_date, df)
            )

        time.sleep(NSE_REQUEST_DELAY)

    session.close()

    if len(found_files) < required_file_count:
        print(
            f"❌ Could not obtain the latest delivery file "
            f"and {DELIVERY_AVERAGE_DAYS} prior NSE "
            "trading-day delivery files."
        )

        return (
            None,
            {},
            []
        )

    # The search starts from today and moves backwards,
    # so the first file is the latest available trading day.
    latest_date, latest_df = found_files[0]

    def prepare_delivery_dict(df):
        # We only want normal equity (EQ) series.
        df = df.copy()

        df["SERIES"] = (
            df["SERIES"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        df = df[df["SERIES"] == "EQ"]

        df["SYMBOL"] = (
            df["SYMBOL"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        df["DELIV_QTY"] = pd.to_numeric(
            df["DELIV_QTY"],
            errors="coerce"
        )

        df = df.dropna(
            subset=["SYMBOL", "DELIV_QTY"]
        )

        # If a symbol somehow appears more than once,
        # keep the last occurrence.
        df = df.drop_duplicates(
            subset=["SYMBOL"],
            keep="last"
        )

        return dict(
            zip(
                df["SYMBOL"],
                df["DELIV_QTY"]
            )
        )

    latest_delivery = prepare_delivery_dict(
        latest_df
    )

    delivery_history_data = [
        (trading_date, prepare_delivery_dict(df))
        for trading_date, df in found_files[1:]
    ]

    print(
        f"\n📦 Latest delivery date   : {latest_date}"
    )
    print(
        f"📦 Prior delivery period  : "
        f"{delivery_history_data[-1][0]} to "
        f"{delivery_history_data[0][0]}"
    )
    print(
        f"📦 Latest EQ symbols      : "
        f"{len(latest_delivery):,}"
    )
    print(
        f"📦 Prior delivery files   : "
        f"{len(delivery_history_data)}"
    )

    return (
        latest_date,
        latest_delivery,
        delivery_history_data
    )


# =========================================================
# CHECK ONE STOCK
# =========================================================

def check_stock(
    stock,
    bro_level,
    latest_delivery_data,
    delivery_history_data,
    latest_delivery_date
):
    """
    Perform two independent checks.

    CHECK 1 - 200 EMA:
        Latest TWO daily closes must be below their
        respective 200 EMA values.

        This check is independent and does NOT block
        the execution signal.

    CHECK 2 - Execution:
        1. Close > Open
        2. Close > 10 EMA
        3. Volume > Volume 50 EMA
        4. RSI between 59 and 75
        5. Latest delivery quantity >
           1.5 x the prior 20-trading-day average
        6. Close > 50 EMA
        7. Close > 150 EMA
        8. Close > 200 EMA
        9. 50 EMA > 150 EMA
        10. 150 EMA > 200 EMA

        High > BRO is NOT required.

    When all execution conditions are met:
        Entry = latest candle High
        Stop Loss = latest candle Low

    Returns:
        (stock, bro_level) when all conditions are met,
        otherwise None.
    """

    try:
        data = yf.download(
            stock,
            period="1y",
            interval="1d",
            auto_adjust=False,
            progress=False,
        )

    except Exception as e:
        print(
            f"⚠️ yfinance error for {stock}: {e}"
        )
        return None

    if data.empty or len(data) < LONG_EMA_PERIOD:
        print(
            f"⚠️ Not enough price data for {stock}"
        )
        return None

    try:
        # -------------------------------------------------
        # PRICE & VOLUME
        # -------------------------------------------------

        close_prices = get_series(
            data,
            "Close"
        )

        open_prices = get_series(
            data,
            "Open"
        )

        volumes = get_series(
            data,
            "Volume"
        )

        highs = get_series(
            data,
            "High"
        )

        lows = get_series(
            data,
            "Low"
        )

        # -------------------------------------------------
        # PRICE EMA 10
        # -------------------------------------------------

        price_ema_10 = close_prices.ewm(
            span=PRICE_EMA_PERIOD,
            adjust=False
        ).mean()

        # -------------------------------------------------
        # PRICE EMA 200
        # -------------------------------------------------

        price_ema_200 = close_prices.ewm(
            span=LONG_EMA_PERIOD,
            adjust=False
        ).mean()

        # -------------------------------------------------
        # PRICE EMA 50 AND EMA 150
        # -------------------------------------------------

        price_ema_50 = close_prices.ewm(
            span=EMA_50_PERIOD,
            adjust=False
        ).mean()

        price_ema_150 = close_prices.ewm(
            span=EMA_150_PERIOD,
            adjust=False
        ).mean()

        # -------------------------------------------------
        # VOLUME EMA 50
        # -------------------------------------------------

        volume_ema_50 = volumes.ewm(
            span=VOLUME_EMA_PERIOD,
            adjust=False
        ).mean()

        # -------------------------------------------------
        # RSI 14
        # -------------------------------------------------

        rsi_14 = calculate_rsi(
            close_prices
        )

        # -------------------------------------------------
        # LATEST VALUES
        # -------------------------------------------------

        close_price = float(
            close_prices.iloc[-1]
        )

        previous_close = float(
            close_prices.iloc[-2]
        )

        open_price = float(
            open_prices.iloc[-1]
        )

        latest_high = float(
            highs.iloc[-1]
        )

        latest_low = float(
            lows.iloc[-1]
        )

        latest_price_ema = float(
            price_ema_10.iloc[-1]
        )

        latest_50_ema = float(
            price_ema_50.iloc[-1]
        )

        latest_150_ema = float(
            price_ema_150.iloc[-1]
        )

        latest_200_ema = float(
            price_ema_200.iloc[-1]
        )

        previous_200_ema = float(
            price_ema_200.iloc[-2]
        )

        volume = float(
            volumes.iloc[-1]
        )

        latest_volume_ema = float(
            volume_ema_50.iloc[-1]
        )

        latest_rsi = float(
            rsi_14.iloc[-1]
        )

    except (
        KeyError,
        TypeError,
        ValueError,
        IndexError
    ) as e:
        print(
            f"⚠️ Calculation error for {stock}: {e}"
        )
        return None

    # =====================================================
    # PRINT CLOSE PRICE
    # =====================================================

    print(
        f"\n{stock} | Close: {close_price:.2f}"
    )

    # =====================================================
    # CHECK 1: 200 EMA
    # =====================================================

    below_200_ema_two_days = (
        previous_close < previous_200_ema
        and close_price < latest_200_ema
    )

    if below_200_ema_two_days:

        print(
            f"{RED}🔴 200 EMA - 2 DAYS | "
            f"{stock} | "
            f"Yesterday Close: {previous_close:.2f} | "
            f"Yesterday 200 EMA: {previous_200_ema:.2f} | "
            f"Today Close: {close_price:.2f} | "
            f"Today 200 EMA: {latest_200_ema:.2f}"
            f"{RESET}"
        )

    # =====================================================
    # CHECK 2: EXISTING PRICE / VOLUME CONDITIONS
    # =====================================================

    close_above_open = close_price > open_price
    close_above_ema_10 = close_price > latest_price_ema
    volume_above_ema = volume > latest_volume_ema
    rsi_in_range = RSI_MIN <= latest_rsi <= RSI_MAX

    execution_condition_checks = [
        ("1. Close > Open", close_above_open),
        (f"2. Close > {PRICE_EMA_PERIOD} EMA", close_above_ema_10),
        (f"3. Volume > Volume EMA ({VOLUME_EMA_PERIOD})", volume_above_ema),
        (f"4. RSI ({RSI_PERIOD}) {RSI_MIN}-{RSI_MAX}", rsi_in_range),
    ]

    for condition_name, condition_passed in execution_condition_checks:
        status = "PASS" if condition_passed else "FAIL"
        print(f"{condition_name:<38}: {status}")

    price_conditions_met = all(
        condition_passed
        for _, condition_passed in execution_condition_checks
    )

    # =====================================================
    # CHECK 3: EMA TREND FILTER
    # =====================================================

    close_above_50_ema = close_price > latest_50_ema
    close_above_150_ema = close_price > latest_150_ema
    close_above_200_ema = close_price > latest_200_ema
    ema_50_above_150 = latest_50_ema > latest_150_ema
    ema_150_above_200 = latest_150_ema > latest_200_ema

    ema_trend_condition_checks = [
        ("5. Close > 50 EMA", close_above_50_ema),
        ("6. Close > 150 EMA", close_above_150_ema),
        ("7. Close > 200 EMA", close_above_200_ema),
        ("8. 50 EMA > 150 EMA", ema_50_above_150),
        ("9. 150 EMA > 200 EMA", ema_150_above_200),
    ]

    print("\nEMA TREND FILTER:")
    for condition_name, condition_passed in ema_trend_condition_checks:
        status = "PASS" if condition_passed else "FAIL"
        print(f"{condition_name:<38}: {status}")

    ema_trend_condition = all(
        condition_passed
        for _, condition_passed in ema_trend_condition_checks
    )

    # =====================================================
    # CHECK 3: DELIVERY QUANTITY
    # =====================================================

    symbol = clean_symbol(stock)

    latest_delivery_qty = (
        latest_delivery_data.get(symbol)
    )

    if latest_delivery_qty is None:
        print(
            f"⚠️ DELIVERY DATA MISSING | "
            f"{symbol} | "
            f"Latest date: {latest_delivery_date}"
        )

        # Conservative approach:
        # Missing delivery data means the stock
        # cannot satisfy the execution condition.
        return None

    historical_delivery_qtys = []
    missing_history_dates = []

    for delivery_date, delivery_data in delivery_history_data:
        delivery_qty = delivery_data.get(symbol)

        if delivery_qty is None or delivery_qty <= 0:
            missing_history_dates.append(delivery_date)
        else:
            historical_delivery_qtys.append(delivery_qty)

    if missing_history_dates:
        missing_dates = ", ".join(
            str(delivery_date)
            for delivery_date in missing_history_dates
        )

        print(
            f"⚠️ DELIVERY HISTORY MISSING OR INVALID | "
            f"{symbol} | "
            f"Dates: {missing_dates}"
        )
        return None

    if len(historical_delivery_qtys) != DELIVERY_AVERAGE_DAYS:
        print(
            f"⚠️ DELIVERY HISTORY INCOMPLETE | "
            f"{symbol} | Expected: {DELIVERY_AVERAGE_DAYS} | "
            f"Available: {len(historical_delivery_qtys)}"
        )
        return None

    average_delivery_qty = sum(
        historical_delivery_qtys
    ) / DELIVERY_AVERAGE_DAYS

    delivery_ratio = (
        latest_delivery_qty /
        average_delivery_qty
    )

    delivery_condition_met = (
        latest_delivery_qty >
        average_delivery_qty *
        DELIVERY_MULTIPLIER
    )

    print(
        f"📦 DELIVERY | "
        f"{symbol} | "
        f"{latest_delivery_date}: "
        f"{latest_delivery_qty:,.0f} | "
        f"Prior {DELIVERY_AVERAGE_DAYS}-day Avg: "
        f"{average_delivery_qty:,.0f} | "
        f"Ratio: {delivery_ratio:.2f}x"
    )

    if delivery_condition_met:
        print(
            f"📦✅ DELIVERY CONDITION PASSED | "
            f"{symbol} | "
            f"{delivery_ratio:.2f}x > "
            f"{DELIVERY_MULTIPLIER}x "
            f"of the {DELIVERY_AVERAGE_DAYS}-day average"
        )
    else:
        print(
            f"📦❌ DELIVERY CONDITION FAILED | "
            f"{symbol} | "
            f"{delivery_ratio:.2f}x <= "
            f"{DELIVERY_MULTIPLIER}x "
            f"of the {DELIVERY_AVERAGE_DAYS}-day average"
        )

    # =====================================================
    # ALL TEN CONDITIONS
    # =====================================================

    conditions_met = (
        price_conditions_met
        and delivery_condition_met
        and ema_trend_condition
    )

    # =====================================================
    # EXECUTION CONDITION MET
    # =====================================================

    if conditions_met:

        print(
            f"✅ EXECUTION | "
            f"{stock} | "
            f"Close: {close_price:.2f} | "
            f"BRO: {bro_level:.2f} | "
            f"EMA{PRICE_EMA_PERIOD}: "
            f"{latest_price_ema:.2f} | "
            f"EMA50: {latest_50_ema:.2f} | "
            f"EMA150: {latest_150_ema:.2f} | "
            f"EMA200: {latest_200_ema:.2f} | "
            f"Volume: {volume:,.0f} | "
            f"Volume EMA{VOLUME_EMA_PERIOD}: "
            f"{latest_volume_ema:,.0f} | "
            f"RSI{RSI_PERIOD}: "
            f"{latest_rsi:.2f} | "
            f"Delivery Ratio: "
            f"{delivery_ratio:.2f}x"
        )

        # -------------------------------------------------
        # ENTRY = LAST CANDLE HIGH
        # -------------------------------------------------

        print(
            f"{GREEN}🟢 ENTRY: "
            f"{latest_high:.2f}{RESET}"
        )

        # -------------------------------------------------
        # STOP LOSS = LAST CANDLE LOW
        # -------------------------------------------------

        print(
            f"{YELLOW}🟡 STOP LOSS: "
            f"{latest_low:.2f}{RESET}"
        )

        # -------------------------------------------------
        # RETURN STOCK + BRO LEVEL
        # FOR CANCELORDER
        # -------------------------------------------------

        return stock, bro_level

    return None


# =========================================================
# UPDATE CANCELORDER SHEET
# =========================================================

def update_cancel_order_sheet(execution_signals):
    """
    Add Stock and BRO LEVEL to CancelOrder sheet.

    If Stock already exists in CancelOrder,
    do NOT add it again, regardless of BRO LEVEL.
    """

    if not execution_signals:
        return

    try:
        workbook = load_workbook(
            INPUT_FILE
        )

        # -------------------------------------------------
        # CHECK CANCELORDER SHEET
        # -------------------------------------------------

        if CANCEL_SHEET_NAME not in workbook.sheetnames:

            print(
                f"❌ ERROR: "
                f"'{CANCEL_SHEET_NAME}' sheet not found."
            )

            workbook.close()
            return

        sheet = workbook[
            CANCEL_SHEET_NAME
        ]

        # -------------------------------------------------
        # READ EXISTING STOCK NAMES
        # -------------------------------------------------

        existing_stocks = set()

        for row in sheet.iter_rows(
            min_row=2,
            values_only=True
        ):

            existing_stock = row[0]

            if existing_stock is not None:

                existing_stock = (
                    str(existing_stock)
                    .strip()
                    .upper()
                    .replace(".NS", "")
                )

                existing_stocks.add(
                    existing_stock
                )

        # -------------------------------------------------
        # ADD NEW STOCKS ONLY
        # -------------------------------------------------

        added_count = 0

        for stock, bro_level in execution_signals:

            clean_stock_name = (
                stock
                .strip()
                .upper()
                .replace(".NS", "")
            )

            # =============================================
            # STOCK ALREADY EXISTS
            # =============================================

            if clean_stock_name in existing_stocks:

                print(
                    f"⚠️ CancelOrder already contains "
                    f"{clean_stock_name} - "
                    f"not adding again."
                )

                continue

            # =============================================
            # ADD NEW STOCK
            # =============================================

            sheet.append([
                clean_stock_name,
                float(bro_level)
            ])

            existing_stocks.add(
                clean_stock_name
            )

            added_count += 1

            print(
                f"📋 CancelOrder added | "
                f"{clean_stock_name} | "
                f"BRO: {bro_level:.2f}"
            )

        # -------------------------------------------------
        # SAVE EXCEL
        # -------------------------------------------------

        workbook.save(
            INPUT_FILE
        )

        workbook.close()

        if added_count > 0:

            print(
                f"📋 CancelOrder: "
                f"{added_count} new stock(s) added."
            )

    except Exception as e:

        print(
            f"❌ Error updating CancelOrder sheet: {e}"
        )


# =========================================================
# READ EXCEL AND RUN SCANNER
# =========================================================

def run_from_excel():
    """
    Read the Execution sheet and check each NSE stock.

    NSE delivery data is downloaded only once per required day:
        1. Latest available trading day
        2. Prior 20 available trading days
    """

    print("\n" + "=" * 70)
    print("POSITIONAL TRADE SCANNER")
    print("=" * 70)

    # -----------------------------------------------------
    # LOAD DELIVERY DATA ONCE
    # -----------------------------------------------------

    (
        latest_delivery_date,
        latest_delivery_data,
        delivery_history_data
    ) = load_delivery_data()

    if (
        not latest_delivery_data
        or len(delivery_history_data) != DELIVERY_AVERAGE_DAYS
    ):

        print(
            "\n❌ DELIVERY DATA COULD NOT BE LOADED."
        )

        print(
            "❌ Scanner stopped to avoid generating "
            "signals without delivery confirmation."
        )

        return

    # -----------------------------------------------------
    # READ EXECUTION SHEET
    # -----------------------------------------------------

    try:

        df = pd.read_excel(
            INPUT_FILE,
            sheet_name=SHEET_NAME
        )

    except Exception as e:

        print(
            f"❌ Error reading Excel file: {e}"
        )

        return

    execution_signals = []

    # -----------------------------------------------------
    # CHECK EVERY STOCK
    # -----------------------------------------------------

    for _, row in df.iterrows():

        stock = row.get("Stock")

        bro_level = pd.to_numeric(
            row.get("BRO LEVEL"),
            errors="coerce"
        )

        if pd.isna(stock):
            continue

        stock = (
            str(stock)
            .strip()
            .upper()
        )

        if not stock.endswith(".NS"):
            stock = f"{stock}.NS"

        # -------------------------------------------------
        # BRO IS ONLY REQUIRED FOR EXECUTION CHECK
        # -------------------------------------------------

        if pd.isna(bro_level):
            bro_level = 0

        result = check_stock(
            stock,
            float(bro_level),
            latest_delivery_data,
            delivery_history_data,
            latest_delivery_date
        )

        # -------------------------------------------------
        # COLLECT EXECUTION SIGNAL
        # -------------------------------------------------

        if result is not None:

            execution_signals.append(
                result
            )

    # -----------------------------------------------------
    # UPDATE CANCELORDER
    # -----------------------------------------------------

    update_cancel_order_sheet(
        execution_signals
    )

    # -----------------------------------------------------
    # FINAL SUMMARY
    # -----------------------------------------------------

    print("\n" + "=" * 70)
    print("SCAN COMPLETED")
    print("=" * 70)

    print(
        f"Execution signals: "
        f"{len(execution_signals)}"
    )

    if execution_signals:

        print("\nStocks passing ALL 10 conditions:")

        for stock, bro_level in execution_signals:

            print(
                f"  {stock} | "
                f"BRO: {bro_level:.2f}"
            )

    else:

        print(
            "No stock passed all 10 conditions."
        )


# =========================================================
# MAIN
# =========================================================

if __name__ == "__main__":
    run_from_excel()
