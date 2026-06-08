"""stock_monitor.py - Excel Operations for Stock Monitor
Purpose: Handles Excel-related operations for the stock monitor system using xlwings.
Manages reading from valuation model files, updating market data, and writing to monitor files
(stock_monitor_INT.xlsx and stock_monitor_CN.xlsx) for two portfolios (INT and CN).

Key Features:
1. Reads opportunity data from valuation models based on portfolio codes.
2. Updates market data (prices, forex rates, yields) in models and monitor files.
3. Writes portfolio data to the Opportunities sheet in monitor files.
4. Supports skip mode to bypass market data updates and avoid unnecessary model saves.
5. Ensures robust error handling for Excel operations.

Dependencies:
- xlwings: For Excel automation.
- pandas: For data manipulation.
- smart_value.data.*: For data positions and utilities.
- smart_value.tools.find_docs: For file path management.
- portfolio_management: For portfolio allocation logic.
"""

import xlwings as xw
from smart_value.data.forex_data import ForexData
from smart_value.data.yq_data import get_price_dict
from smart_value.tools.find_docs import get_model_paths, get_monitor_path
from smart_value.data.model_data import thesis_pos
from smart_value.data.monitor_data import (
    portfolio_mgmt_pos,
    opportunities_headers
)
from smart_value.data.fred_data import get_riskfree_rate, get_us_prime_rate
from smart_value.tools.portfolio_management import update_monitor_data


def update_monitor(skip=True):
    """Update the stock monitor for both INT and CN portfolios.

    Args:
        skip (bool): If True, skips market data updates (yields, prices, forex).

    Steps:
    1. Update market yields and retrieve portfolio assumptions (if not skip).
    2. Process models, update data (if not skip), and collect opportunities by portfolio.
    3. Update each monitor file with portfolio data and allocation weights.
    """
    model_paths = get_model_paths()

    # Step 1: Update market yields and retrieve assumptions
    assumptions = {}
    for portfolio_code in ['INT', 'CN']:
        monitor_path = get_monitor_path(portfolio_code)
        assumptions[portfolio_code] = {}
        if not skip:
            try:
                with xw.App(visible=False) as app:
                    monitor_wb = app.books.open(monitor_path)
                    portfolio_mgmt_sheet = monitor_wb.sheets['Portfolio_Mgmt']
                    assumptions[portfolio_code] = {
                        "strong_buy_hurdle": portfolio_mgmt_sheet.range(portfolio_mgmt_pos["strong_buy_hurdle"]).value,
                        "standard_entry_hurdle": portfolio_mgmt_sheet.range(portfolio_mgmt_pos["standard_entry_hurdle"]).value,
                        "standard_exit_hurdle": portfolio_mgmt_sheet.range(portfolio_mgmt_pos["standard_exit_hurdle"]).value,
                        "strong_sell_hurdle": portfolio_mgmt_sheet.range(portfolio_mgmt_pos["strong_sell_hurdle"]).value
                    }
                    monitor_wb.save()
                    monitor_wb.close()
            except Exception as e:
                print(f"Error updating monitor file for {portfolio_code}: {e}")

    # Step 2: Process models and collect opportunities
    forex_data = None
    price_dict = None
    forex_cache = {}  # Cache for forex rates to avoid redundant API calls

    if not skip:
        try:
            forex_data = ForexData()
        except Exception as e:
            print(f"Error retrieving forex data: {e}")

        try:
            price_dict = get_price_dict(model_paths)
        except Exception as e:
            print(f"Error retrieving price dictionary: {e}")

    opportunities_dict = {'INT': [], 'CN': []}

    for model_path in model_paths:
        print(f"Processing {model_path}...")
        try:
            with xw.App(visible=False) as app:
                workbook = app.books.open(model_path)
                thesis_sheet = workbook.sheets['Thesis']
                need_save = False

                if not skip:
                    # Update market price
                    symbol = thesis_sheet.range(thesis_pos['symbol']).value
                    if price_dict and symbol in price_dict:
                        thesis_sheet.range(thesis_pos['price']).value = price_dict[symbol]
                        need_save = True

                    # Update forex rate with caching and same-currency check
                    price_currency = thesis_sheet.range(thesis_pos['price_currency']).value
                    report_currency = thesis_sheet.range(thesis_pos['report_currency']).value
                    if price_currency and report_currency:
                        if price_currency == report_currency:
                            # Same currency, rate is always 1
                            fx_rate = 1
                        else:
                            # Different currencies - check cache or fetch
                            cache_key = (report_currency, price_currency)
                            if cache_key in forex_cache:
                                fx_rate = forex_cache[cache_key]
                            elif forex_data:
                                try:
                                    fx_rate = forex_data.get_rate(report_currency, price_currency)
                                    forex_cache[cache_key] = fx_rate
                                except Exception as e:
                                    print(f"Error getting forex rate for {report_currency}/{price_currency}: {e}")
                                    fx_rate = None
                                    forex_cache[cache_key] = None
                            else:
                                fx_rate = None
                        if fx_rate is not None:
                            thesis_sheet.range(thesis_pos['fx_rate']).value = fx_rate
                            need_save = True

                    # Update assumptions (hurdles -> yields in model)
                    portfolio_code = thesis_sheet.range(thesis_pos['portfolio_code']).value
                    if portfolio_code in assumptions:
                        # Mapping from monitor hurdles to model yield positions
                        hurdle_to_yield = {
                            "strong_buy_hurdle": "strong_buy_yield",
                            "standard_entry_hurdle": "standard_entry_yield",
                            "standard_exit_hurdle": "standard_exit_yield",
                            "strong_sell_hurdle": "strong_sell_yield",
                        }
                        for hurdle_key, yield_key in hurdle_to_yield.items():
                            if hurdle_key in assumptions[portfolio_code]:
                                value = assumptions[portfolio_code][hurdle_key]
                                if value is not None:
                                    thesis_sheet.range(thesis_pos[yield_key]).value = value
                                    need_save = True
                    else:
                        print(f"Invalid portfolio_code {portfolio_code} in {model_path}")
                        # Do not continue here to still allow opportunity extraction

                # Extract opportunity data (always, regardless of skip)
                portfolio_code = thesis_sheet.range(thesis_pos['portfolio_code']).value
                if portfolio_code in opportunities_dict:
                    opportunity = read_opportunity(thesis_sheet)
                    if opportunity:
                        opportunities_dict[portfolio_code].append(opportunity)
                else:
                    print(f"Invalid portfolio_code {portfolio_code} in {model_path}")

                if need_save:
                    workbook.save()
                workbook.close()
        except Exception as e:
            print(f"Error processing model {model_path}: {e}")

    # Step 3: Update each monitor file
    for portfolio_code in ['INT', 'CN']:
        monitor_path = get_monitor_path(portfolio_code)
        print(f"Updating monitor file for {portfolio_code}...")
        try:
            with xw.App(visible=False) as app:
                monitor_wb = app.books.open(monitor_path)
                update_monitor_data(monitor_wb, opportunities_dict[portfolio_code])
                monitor_wb.save()
                monitor_wb.close()
        except Exception as e:
            print(f"Error updating monitor for {portfolio_code}: {e}")

    print("Update completed successfully.")


def read_opportunity(thesis_sheet):
    """Read opportunity data from a model's Thesis sheet.

    Args:
        thesis_sheet (xlwings.Sheet): The Thesis sheet from a valuation model.

    Returns:
        MonitorStock: Object containing extracted opportunity data, or None if invalid.
    """
    try:
        return MonitorStock(thesis_sheet)
    except Exception as e:
        print(f"Error reading opportunity: {e}")
        return None


class MonitorStock:
    """Represents a stock opportunity with data extracted from a valuation model.
    Attributes are dynamically created based on thesis_pos mapping.
    """

    def __init__(self, thesis_sheet):
        """Initialize attributes by reading from the Thesis sheet.

        Args:
            thesis_sheet (xlwings.Sheet): The 'Thesis' sheet from a valuation model.
        """
        # Starts with attributes that exist in both thesis_pos and opportunities_headers.
        valid_attrs = set(thesis_pos.keys()) & set(opportunities_headers.keys())

        # Manually add any extra attributes you want to include
        extra_attrs = {"holding_period"}
        valid_attrs |= extra_attrs

        for attr in valid_attrs:
            try:
                value = thesis_sheet.range(thesis_pos[attr]).value
                setattr(self, attr, value)
            except Exception as e:
                print(f"Warning: Could not set attribute {attr}: {str(e)}")
                setattr(self, attr, None)

        # Ensure required attributes for monitor
        if not hasattr(self, 'is_selected'):
            self.is_selected = False
