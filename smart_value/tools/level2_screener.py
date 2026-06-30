import yfinance as yf
import pandas as pd
import numpy as np
import time
import xlwings as xw

"""
Script to scrape financial data from Yahoo Finance and calculate Intrinsic Value
for a financial stock screener using the Gordon Growth Model variant.

Valuation Logic:
Fair P/TBV ≈ (ROTCE - g) / (k - g)
* Note: Due to yfinance limitations, Total Equity is used as a proxy for TBV, 
  and standard Net Income is used for ROTCE (ROE).
"""

# Global parameters
EXCEL_FILE_PATH = 'financial_models/level2_screener.xlsx'
COST_OF_EQUITY = 0.10  # k = 10%
TERMINAL_GROWTH = 0.02  # g = 2%

rate_to_usd = {
    'USD': 1.0,
    'CNY': 1 / 7.2,  # Updated to 7.2 based on original script hardcode notes
    'HKD': 0.13,
    'MOP': 0.12,
    'JPY': 1 / 142.63,
    'EUR': 1.1381
}


def get_exchange_rate(market_currency, report_currency):
    """Calculate FX rate between market and report currencies."""
    try:
        return rate_to_usd[report_currency] / rate_to_usd[market_currency]
    except KeyError:
        return np.nan


def get_ticker_data(ticker, retries=3, wait_time=10):
    """Enhanced financial data retrieval fetching Net Income and Total Equity."""
    for attempt in range(retries):
        try:
            stock = yf.Ticker(ticker)
            info = stock.info

            # Base data structure
            data = {
                'Ticker': ticker,
                'Company Name': info.get('shortName', 'N/A'),
                'Industry': info.get('industry', 'N/A'),
                'Market Price': info.get('currentPrice', np.nan),
                'Market Currency': info.get('currency', 'N/A'),
                'Market Capitalization': info.get('marketCap', np.nan),
                '52 week high': info.get('fiftyTwoWeekHigh', np.nan),
                '52 week low': info.get('fiftyTwoWeekLow', np.nan),
                'trailingAnnualDividendRate': info.get('trailingAnnualDividendRate', np.nan),
                'Report Currency': info.get('financialCurrency', 'N/A'),
                'Net Income': np.nan,
                'Total Equity': np.nan
            }

            # Get Net Income from Income Statement
            try:
                financials = stock.financials.sort_index(axis=1, ascending=False)
                if not financials.empty:
                    latest = financials.iloc[:, 0]
                    data['Net Income'] = latest.get('Net Income', np.nan)
            except Exception as e:
                print(f"Financials error for {ticker}: {e}")

            # Get Total Equity from Balance Sheet
            try:
                balance_sheet = stock.balance_sheet.sort_index(axis=1, ascending=False)
                if not balance_sheet.empty:
                    latest_bs = balance_sheet.iloc[:, 0]
                    # Try common keys for Equity
                    equity = latest_bs.get('Stockholders Equity', np.nan)
                    if pd.isna(equity):
                        equity = latest_bs.get('Total Equity Gross Minority Interest', np.nan)
                    if pd.isna(equity):
                        equity = latest_bs.get('Common Stock Equity', np.nan)

                    data['Total Equity'] = equity
            except Exception as e:
                print(f"Balance sheet error for {ticker}: {e}")

            return data
        except Exception as e:
            print(f"Attempt {attempt + 1} failed for {ticker}: {e}")
            time.sleep(wait_time)
    return {'Ticker': ticker}


def update_level2_screener(sheet_name):
    """Main update function computing Intrinsic Value."""
    print("Connecting...")
    app = xw.App(visible=False)
    try:
        wb = app.books.open(EXCEL_FILE_PATH)
    except Exception as e:
        print(f"Failed to open workbook: {e}")
        app.quit()
        return

    try:
        sheet = wb.sheets[sheet_name]
    except KeyError:
        print(f"Sheet '{sheet_name}' not found.")
        wb.close()
        app.quit()
        return

    # Clear existing data except row 1 (Columns C through R)
    sheet.range('C2:R1048576').clear_contents()

    # Get tickers from column B
    tickers = sheet.range('B2').expand('down').value
    if not tickers:
        print("No tickers found.")
        wb.save()
        wb.close()
        app.quit()
        return
    tickers = [tickers] if isinstance(tickers, str) else tickers

    # Process data
    total = len(tickers)
    data_list = []
    print(f"Processing {total} tickers:")
    for idx, t in enumerate(tickers, 1):
        if not t:  # Skip empty cells
            continue
        print(f"\r  Progress: {idx}/{total} ({t})", end="")
        data = get_ticker_data(t)
        data_list.append(data)
    print("\nProcessing complete.")

    df = pd.DataFrame(data_list)

    # 1. Base Currency and Metric Calculations
    df['FX Rate'] = df.apply(
        lambda x: get_exchange_rate(x['Market Currency'], x['Report Currency']), axis=1
    )
    df['Dividend Yield'] = df['trailingAnnualDividendRate'] / df['Market Price']

    # Scale Total Equity to Billions for output format
    df['Total Equity (B)'] = df['Total Equity'] / 1e9

    # 2. Return on Tangible Common Equity (Proxy: Net Income / Total Equity)
    df['ROTCE'] = df['Net Income'] / df['Total Equity'].replace(0, np.nan)

    # 3. Valuation Math: Fair P/B = (ROTCE - g) / (k - g)
    df['Fair P/B'] = (df['ROTCE'] - TERMINAL_GROWTH) / (COST_OF_EQUITY - TERMINAL_GROWTH)

    # Calculate Total Equity Per Share (Adjusted to Market Currency)
    # Total Equity per Share = (Total Equity * FX Rate) / (Market Cap / Price)
    df['Equity Per Share'] = (df['Total Equity'] * df['FX Rate'] * df['Market Price']) / df[
        'Market Capitalization'].replace(0, np.nan)

    # Intrinsic Value = Fair P/B * Equity Per Share
    df['Intrinsic Value'] = df['Fair P/B'] * df['Equity Per Share']

    # 4. Upside/Downside Differential
    df['% from Value'] = (df['Intrinsic Value'] - df['Market Price']) / df['Market Price'].replace(0, np.nan)

    # Add dummy column for percent_from_low to align output columns for Excel formula
    df['percent_from_low'] = np.nan

    # 5. Write to Excel mapping to columns C through R
    output_cols = [
        'Company Name', 'Industry', 'Market Price', 'Market Currency',
        'Market Capitalization', '52 week high', '52 week low', 'percent_from_low',
        'Dividend Yield', 'Net Income', 'Total Equity (B)', 'Report Currency',
        'FX Rate', 'ROTCE', 'Intrinsic Value', '% from Value'
    ]

    # Fill missing columns with NaN to prevent KeyError if entirely missing
    for col in output_cols:
        if col not in df.columns:
            df[col] = np.nan

    sheet.range('C2').options(index=False, header=False).value = df[output_cols].values

    # Insert formula in column J (percent_from_low)
    valid_tickers = [t for t in tickers if t]
    if len(valid_tickers) > 0:
        last_row = 1 + len(valid_tickers)
        j_range = f'J2:J{last_row}'
        sheet.range(j_range).formula = '=E2/I2-1'

    wb.save()
    wb.close()
    app.quit()
    print(f"Update complete for '{sheet_name}'.")


if __name__ == "__main__":
    VALID_SHEETS = ['hk_screener', 'cn_screener', 'us_screener']
    sheet_to_update = input("Enter the sheet to update (hk_screener, cn_screener, us_screener): ")
    if sheet_to_update in VALID_SHEETS:
        update_level2_screener(sheet_to_update)
    else:
        print("Invalid sheet name.")
