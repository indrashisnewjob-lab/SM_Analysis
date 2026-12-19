
import os

import pandas as pd
import yfinance as yf
from openpyxl import load_workbook


# -----------------------------
# SETTINGS
# -----------------------------

INPUT_FILE = os.path.join(
    os.environ["OneDrive"],
    "Positional_Trade.xlsx"
)

SHEET_NAME = "WeeklyBreakout"
EXECUTION_SHEET_NAME = "Execution"

EMA_PERIOD = 10


# -----------------------------
# CHECK STOCK
# -----------------------------

def check_stock(stock, bro_level):
    """
    Move stock only when BOTH conditions are satisfied
    for TWO consecutive trading days.

    1. Close < BRO LEVEL
    2. Close < Daily 10 EMA
    """

    try:

        data = yf.download(
            stock,
            period="3mo",
            interval="1d",
            auto_adjust=False,
            progress=False,
        )

    except Exception as e:

        print(f"Download error | {stock} | {e}")

        return False

    if data.empty:
        return False

    # Handle yfinance MultiIndex columns.
    close_series = data["Close"]

    if isinstance(close_series, pd.DataFrame):
        close_series = close_series.iloc[:, 0]

    close_series = pd.to_numeric(
        close_series,
        errors="coerce"
    ).dropna()

    if len(close_series) < EMA_PERIOD + 1:
        return False

    # -----------------------------
    # CALCULATE DAILY EMA 10
    # -----------------------------

    ema_series = close_series.ewm(
        span=EMA_PERIOD,
        adjust=False
    ).mean()

    # -----------------------------
    # GET LATEST TWO DAYS
    # -----------------------------

    yesterday_close = float(
        close_series.iloc[-2]
    )

    today_close = float(
        close_series.iloc[-1]
    )

    yesterday_ema = float(
        ema_series.iloc[-2]
    )

    today_ema = float(
        ema_series.iloc[-1]
    )

    # -----------------------------
    # PRINT LATEST STOCK PRICE
    # -----------------------------

    print(
    f"{stock} | Close: {today_close:.2f} | "
    f"10 EMA: {today_ema:.2f}"
    )

    # -----------------------------
    # YESTERDAY CONDITIONS
    # -----------------------------

    yesterday_below_bro = (
        yesterday_close < bro_level
    )

    yesterday_below_ema = (
        yesterday_close < yesterday_ema
    )

    # -----------------------------
    # TODAY CONDITIONS
    # -----------------------------

    today_below_bro = (
        today_close < bro_level
    )

    today_below_ema = (
        today_close < today_ema
    )

    # -----------------------------
    # TWO CONSECUTIVE DAY CHECK
    # -----------------------------

    if (
        yesterday_below_bro
        and yesterday_below_ema
        and today_below_bro
        and today_below_ema
    ):

        print(
            f"\n✅ TWO-DAY SIGNAL | {stock}\n"
            f"Yesterday Close: {yesterday_close:.2f} | "
            f"Yesterday EMA: {yesterday_ema:.2f}\n"
            f"Today Close: {today_close:.2f} | "
            f"Today EMA: {today_ema:.2f} | "
            f"BRO: {bro_level:.2f}"
        )

        return True

    return False


# -----------------------------
# MOVE TO EXECUTION
# -----------------------------

def move_to_execution(rows_to_move):
    """
    Move Stock and BRO LEVEL from WeeklyBreakout
    to Execution sheet.

    Only Stock and BRO LEVEL are copied.
    """

    if not rows_to_move:
        return

    try:

        workbook = load_workbook(INPUT_FILE)

        if EXECUTION_SHEET_NAME not in workbook.sheetnames:

            print(
                f"❌ ERROR: '{EXECUTION_SHEET_NAME}' sheet not found."
            )

            workbook.close()

            return

        weekly_sheet = workbook[SHEET_NAME]

        execution_sheet = workbook[EXECUTION_SHEET_NAME]

        # -----------------------------
        # FIND HEADERS
        # -----------------------------

        weekly_headers = {}

        for cell in weekly_sheet[1]:

            if cell.value is not None:

                weekly_headers[
                    str(cell.value).strip().upper()
                ] = cell.column

        execution_headers = {}

        for cell in execution_sheet[1]:

            if cell.value is not None:

                execution_headers[
                    str(cell.value).strip().upper()
                ] = cell.column

        if "STOCK" not in weekly_headers:

            print(
                "❌ 'Stock' column not found in WeeklyBreakout."
            )

            workbook.close()

            return

        if "BRO LEVEL" not in weekly_headers:

            print(
                "❌ 'BRO LEVEL' column not found in WeeklyBreakout."
            )

            workbook.close()

            return

        if "STOCK" not in execution_headers:

            print(
                "❌ 'Stock' column not found in Execution."
            )

            workbook.close()

            return

        if "BRO LEVEL" not in execution_headers:

            print(
                "❌ 'BRO LEVEL' column not found in Execution."
            )

            workbook.close()

            return

        weekly_stock_col = weekly_headers["STOCK"]

        weekly_bro_col = weekly_headers["BRO LEVEL"]

        execution_stock_col = execution_headers["STOCK"]

        execution_bro_col = execution_headers["BRO LEVEL"]

        # -----------------------------
        # FIND EXISTING EXECUTION STOCKS
        # -----------------------------

        existing_stocks = set()

        for row in execution_sheet.iter_rows(
            min_row=2,
            values_only=True
        ):

            value = row[execution_stock_col - 1]

            if value is not None:

                existing_stocks.add(
                    str(value)
                    .strip()
                    .upper()
                    .replace(".NS", "")
                )

        # -----------------------------
        # PROCESS ROWS FROM BOTTOM
        # -----------------------------

        rows_to_delete = []

        for row_number, stock, bro_level in rows_to_move:

            clean_stock = (
                str(stock)
                .strip()
                .upper()
                .replace(".NS", "")
            )

            # Avoid duplicate stock in Execution.
            if clean_stock in existing_stocks:

                print(
                    f"⚠️ {clean_stock} already exists in Execution. "
                    f"Removing from WeeklyBreakout."
                )

                rows_to_delete.append(row_number)

                continue

            # -----------------------------
            # ADD TO EXECUTION
            # -----------------------------

            new_row = execution_sheet.max_row + 1

            execution_sheet.cell(
                row=new_row,
                column=execution_stock_col,
                value=clean_stock
            )

            execution_sheet.cell(
                row=new_row,
                column=execution_bro_col,
                value=float(bro_level)
            )

            print(
                f"📋 MOVED TO EXECUTION | "
                f"{clean_stock} | BRO: {float(bro_level):.2f}"
            )

            existing_stocks.add(clean_stock)

            rows_to_delete.append(row_number)

        # -----------------------------
        # DELETE FROM WEEKLYBREAKOUT
        # -----------------------------

        for row_number in sorted(
            rows_to_delete,
            reverse=True
        ):

            weekly_sheet.delete_rows(row_number)

        workbook.save(INPUT_FILE)

        workbook.close()

        print(
            f"\n📋 {len(rows_to_delete)} stock(s) "
            f"moved to Execution."
        )

    except Exception as e:

        print(
            f"❌ Error updating Excel: {e}"
        )


# -----------------------------
# RUN FROM EXCEL
# -----------------------------

def run_from_excel():
    """
    Read WeeklyBreakout and check every listed NSE stock.
    """

    df = pd.read_excel(
        INPUT_FILE,
        sheet_name=SHEET_NAME
    )

    rows_to_move = []

    for index, row in df.iterrows():

        stock = row.get("Stock")

        bro_level = pd.to_numeric(
            row.get("BRO LEVEL"),
            errors="coerce"
        )

        if pd.isna(stock) or pd.isna(bro_level):
            continue

        stock = str(stock).strip().upper()

        original_stock = stock

        if not stock.endswith(".NS"):
            stock = f"{stock}.NS"

        # -----------------------------
        # CHECK STOCK
        # -----------------------------

        condition_met = check_stock(
            stock,
            float(bro_level)
        )

        if condition_met:

            # Excel row = dataframe index + 2
            # because row 1 contains headers.

            excel_row = index + 2

            rows_to_move.append(
                (
                    excel_row,
                    original_stock,
                    float(bro_level)
                )
            )

    # -----------------------------
    # MOVE MATCHING STOCKS
    # -----------------------------

    move_to_execution(
        rows_to_move
    )


# -----------------------------
# MAIN
# -----------------------------

if __name__ == "__main__":

    run_from_excel()