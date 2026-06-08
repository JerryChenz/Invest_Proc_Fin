"""This file records the positions in the valuation model."""

thesis_pos = {
    # Model Information Section
    "last_revision": "E3",
    "portfolio_code": "E4",
    "is_selected": "E5",
    # Company Information Section
    "name": "C4",
    "symbol": "C5",
    "price": "C6",  # Aka. Market Price
    "price_currency": "C7",  # Aka. Market Currency
    "shares_outstanding": "C8",
    "report_currency": "C9",
    "fx_rate": "C10",
    "market_annual_return": "E7",  # Aka. Market Implied Annual Return
    "expected_equity_value": "E8",
    "update_after": "E11",
    # Valuation Assumptions Section
    "holding_period": "C14",  # Aka. Investment Horizon (n)
    "hurdle_rate": "C15",
    "forward_hurdle_rate": "C16",
    # IRR Target Section
    "strong_buy_yield": "E14",
    "standard_entry_yield": 'E15',
    "standard_exit_yield": "E16",
    "strong_sell_yield": "E17",
    # Price Target Section
    "strong_buy_price": "C20",
    "standard_entry_price": 'C21',
    "standard_exit_price": "C22",
    "strong_sell_price": "C23"
}

user_data_pos = {
    'Thesis': [
        "E3:E5",
        "C4:C11",
        "C14:C16",
        "E14:E17"
    ],
    'Data': [
        "C1",
        "C3:M40",
        "B9:B10",
        "B17",
        "B32:B40"
    ],
    'NAV': [
        "C1",
        "C4:D11", "G4:H11",
        "C15:D23", "G15:H23",
        "C27:C30", "C33",
        "C36:C39", "C42",
        "G27", "G29:H29"
    ],
    'OE': [
        "A13:A16",
        "C4", "C22:C25", "C27:C28", "C34:C35", "C45", "E3:E45",
        "C49:C50", "E48:E53"
    ],
    'MoS': [
        "E3:E16"
    ]
}
