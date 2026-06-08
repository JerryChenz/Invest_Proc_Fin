import pandas as pd
from smart_value.tools.find_docs import col_to_num
from smart_value.data.monitor_data import (portfolio_mgmt_pos, opportunities_headers, opportunities_start_row)
import smart_value.tools.create_markdown


def calculate_allocation_weight(market_annual_return, is_selected, years, p, incorrect_loss):
    """
    Calculate the allocation weight for an opportunity using a modified Kelly Criterion.
    ... (unchanged)
    """
    # Basic eligibility checks
    if market_annual_return is None or years is None or years <= 0:
        return 0.0

    if market_annual_return <= 0:
        return 0.0

    w = market_annual_return
    if w == 0:
        return 0.0

    total_gain = (1 + market_annual_return) ** years - 1

    loss_magnitude = abs(incorrect_loss) if incorrect_loss != 0 else 0.5
    if loss_magnitude == 0:
        return 0.0

    b = total_gain / loss_magnitude

    q = 1 - p
    full_kelly = (b * p - q) / b

    if is_selected == "Y":
        kelly = full_kelly / 2
    else:
        kelly = full_kelly / 3

    allocation_weight = max(0.0, kelly)
    return allocation_weight


def update_monitor_data(monitor_wb, opportunities):
    """
    Update the Opportunities sheet with latest data and calculated allocation weights.
    """
    sheet = monitor_wb.sheets['Opportunities']
    portfolio_mgmt_sheet = monitor_wb.sheets['Portfolio_Mgmt']

    p = portfolio_mgmt_sheet.range(portfolio_mgmt_pos['correct_chance']).value
    incorrect_loss = portfolio_mgmt_sheet.range(portfolio_mgmt_pos['incorrect_loss']).value

    # Calculate allocation weights
    for opp in opportunities:
        market_annual_return = getattr(opp, 'market_annual_return', None)
        is_selected = getattr(opp, 'is_selected', None)
        years = getattr(opp, 'holding_period', None)

        opp.allocation_weight = calculate_allocation_weight(
            market_annual_return, is_selected, years, p, incorrect_loss
        )

    # Sort
    opportunities.sort(key=lambda opp: getattr(opp, 'market_annual_return', float('-inf')), reverse=True)

    # Write to Excel
    start_row = opportunities_start_row
    buffer = 100
    last_row = start_row + buffer - 1

    sheet.range(f"B{start_row}:AA{last_row}").clear_contents()

    column_order = sorted(opportunities_headers.keys(), key=lambda x: col_to_num(opportunities_headers[x]))

    data = [{attr: getattr(opp, attr, None) for attr in column_order} for opp in opportunities]
    df = pd.DataFrame(data, columns=column_order)

    # Write (handles empty case safely)
    if not df.empty:
        sheet.range(f"B{int(start_row)}").options(pd.DataFrame, header=False, index=False).value = df
        print(f"Successfully updated {len(opportunities)} opportunities for this portfolio.")
    else:
        print("No opportunities found for this portfolio. Cleared the sheet.")

    # Generate markdown only if there is data (prevents read error on empty sheet)
    try:
        if len(opportunities) > 0:
            smart_value.tools.create_markdown.generate_monitor_md()
        else:
            print("Skipping markdown generation (no opportunities).")
    except Exception as e:
        print(f"Warning: Could not generate markdown report: {e}")


if __name__ == '__main__':
    # Fixed test calls (removed extra argument)
    selected_weight = calculate_allocation_weight(0.26, "Y", 3, 0.60, -0.75)
    assert round(selected_weight * 100, 1) == 15.0, f"Incorrect Half Kelly: got {round(selected_weight * 100, 1)}%"

    non_selected_weight = calculate_allocation_weight(0.26, "N", 3, 0.60, -0.75)
    assert round(non_selected_weight * 100, 1) == 10.0, f"Incorrect 1/3 Kelly: got {round(non_selected_weight * 100, 1)}%"

    print("All tests passed!")
