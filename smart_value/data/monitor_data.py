"""This file records the positions/headers in the stock monitor."""

portfolio_mgmt_pos = {
    "strong_buy_hurdle": "$C$5",
    "standard_entry_hurdle": "$C$6",
    "standard_exit_hurdle": "$C$7",
    "strong_sell_hurdle": "$C$8",
    "min_cash_reserve": "$C$30",
    "max_holdings": "C42",
    "single_investment_cap": "C43",
    "correct_chance": "C48",  # AKA. Valuation Confidence (p)
    "incorrect_loss": "C49"  # AKA. Expected Loss if wrong (l)
}

opportunities_headers = {
    "symbol": "B",
    "name": "C",
    "price": "D",
    "price_currency": "E",
    "market_annual_return": "F",
    "allocation_weight": "G",
    "strong_buy_price": "H",
    "expected_equity_value": "I",
    "strong_sell_price": "J",
    "standard_entry_price": "K",
    "standard_exit_price": "L",
    "update_after": "M",
    "is_selected": "N"
}

# start row of the Opportunities.
opportunities_start_row = 3
