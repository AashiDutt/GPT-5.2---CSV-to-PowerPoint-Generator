"""Shared utilities and constants."""

import math
from typing import List


# Chart color scheme
CHART_COLORS = ["01EF63", "203147"]  # Bright green, dark blue/navy

# Column detection keywords
DATE_KEYWORDS = ["date", "time", "month", "year", "period", "week"]
MONEY_KEYWORDS = [
    "mrr",
    "revenue",
    "income",
    "sales",
    "cost",
    "expense",
    "cash",
    "balance",
    "burn",
    "price",
    "amount",
    "fee",
]
PERCENTAGE_KEYWORDS = ["margin", "rate", "ratio", "pct", "percent", "change", "growth"]
REVENUE_KEYWORDS = ["revenue", "mrr", "income", "sales"]
COST_KEYWORDS = ["cost", "cogs", "expense"]


def safe_float(x) -> float:
    """Convert value to float safely, returning 0.0 on failure."""
    try:
        if x is None:
            return 0.0
        if isinstance(x, (int, float)):
            return float(x)
        return float(str(x).replace(",", "").replace("$", ""))
    except Exception:
        return 0.0


def fmt_money(v: float) -> str:
    """Format a number as money with K/M suffixes."""
    sign = "-" if v < 0 else ""
    v = abs(v)
    if v >= 1_000_000:
        return f"{sign}${v/1_000_000:.2f}M"
    if v >= 1_000:
        return f"{sign}${v/1_000:.1f}K"
    return f"{sign}${v:.0f}"


def fmt_pct(v: float) -> str:
    """Format a number as percentage."""
    if v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v))):
        return "n/a"
    return f"{v*100:.1f}%"


def find_date_columns(columns: List[str]) -> List[str]:
    """Find columns that appear to contain date/time data."""
    return [c for c in columns if any(kw in c.lower() for kw in DATE_KEYWORDS)]


def is_money_column(col_name: str) -> bool:
    """Check if column name suggests it contains money values."""
    return any(kw in col_name.lower() for kw in MONEY_KEYWORDS)


def is_percentage_column(col_name: str) -> bool:
    """Check if column name suggests it contains percentage values."""
    return any(kw in col_name.lower() for kw in PERCENTAGE_KEYWORDS)


def find_revenue_columns(columns: List[str]) -> List[str]:
    """Find columns that appear to contain revenue data."""
    return [c for c in columns if any(kw in c.lower() for kw in REVENUE_KEYWORDS)]


def find_cost_columns(columns: List[str]) -> List[str]:
    """Find columns that appear to contain cost data."""
    return [c for c in columns if any(kw in c.lower() for kw in COST_KEYWORDS)]
