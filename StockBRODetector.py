import os

import pandas as pd
import yfinance as yf
from openpyxl import load_workbook


# -----------------------------
# SETTINGS
# -----------------------------
INPUT_FILE = os.path.join(os.environ["OneDrive"], "Positional_Trade.xlsx")
SHEET_NAME = "WeeklyBreakout"
EXECUTION_SHEET_NAME = "Execution"

EMA_PERIOD = 10


def check_stock(stock, bro_level):
    """
    Print every stock's latest close price.
    If Close is below both BRO and daily EMA,
    return True so the stock can be moved to Execution.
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
        return False

    if data.empty or len(data) < EMA_PERIOD:
        return False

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

        return True

    return False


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
            print("❌ 'Stock' column not found in WeeklyBreakout.")
            workbook.close()
            return

        if "BRO LEVEL" not in weekly_headers:
            print("❌ 'BRO LEVEL' column not found in WeeklyBreakout.")
            workbook.close()
            return

        if "STOCK" not in execution_headers:
            print("❌ 'Stock' column not found in Execution.")
            workbook.close()
            return

        if "BRO LEVEL" not in execution_headers:
            print("❌ 'BRO LEVEL' column not found in Execution.")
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
                    str(value).strip().upper().replace(".NS", "")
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

            # Avoid duplicate stock in Execution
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
            f"📋 {len(rows_to_delete)} stock(s) moved to Execution."
        )

    except Exception as e:
        print(
            f"❌ Error updating Excel: {e}"
        )


def run_from_excel():
    """Read WeeklyBreakout and check every listed NSE stock."""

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


if __name__ == "__main__":
    run_from_excel()