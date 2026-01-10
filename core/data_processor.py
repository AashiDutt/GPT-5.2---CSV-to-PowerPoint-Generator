"""Data transformation and fact computation."""

from typing import Dict

import numpy as np
import pandas as pd

from .utils import (
    find_cost_columns,
    find_date_columns,
    find_revenue_columns,
    fmt_money,
    fmt_pct,
    safe_float,
)


def compute_model_df(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    Compute derived metrics from raw data.

    Args:
        raw_df: Raw DataFrame from CSV

    Returns:
        DataFrame with additional computed columns
    """
    df = raw_df.copy()
    numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()

    # Add net_new_mrr if MRR columns exist
    if "new_mrr" in df.columns and "churned_mrr" in df.columns:
        df["net_new_mrr"] = df["new_mrr"] - df["churned_mrr"]

    # Add gross margin if revenue and cost columns exist
    revenue_cols = find_revenue_columns(df.columns.tolist())
    cost_cols = find_cost_columns(df.columns.tolist())

    if revenue_cols and cost_cols:
        revenue = df[revenue_cols[0]]
        cost = df[cost_cols[0]]
        df["gross_margin"] = ((revenue - cost) / revenue.replace(0, pd.NA)).fillna(0)

    # Add percentage change columns for first 5 numeric columns
    for col in numeric_cols[:5]:
        if col not in df.columns:
            continue
        df[f"{col}_change"] = df[col].pct_change().fillna(0)

    return df


def compute_facts(model_df: pd.DataFrame) -> Dict[str, str]:
    """
    Compute summary facts from the model DataFrame.

    Args:
        model_df: Processed DataFrame with computed columns

    Returns:
        Dictionary of fact names to formatted values
    """

    def delta(a: float, b: float) -> float:
        """Calculate percentage change."""
        return 0.0 if a == 0 else (b - a) / a

    if len(model_df) == 0:
        return {"error": "No data"}

    first = model_df.iloc[0]
    last = model_df.iloc[-1]

    # Determine the period column
    date_cols = find_date_columns(model_df.columns.tolist())
    period_col = date_cols[0] if date_cols else model_df.columns[0]

    facts = {
        "period": f"{first[period_col]} → {last[period_col]}",
        "row_count": len(model_df),
        "column_count": len(model_df.columns),
    }

    # Add facts for first 5 numeric columns
    numeric_cols = model_df.select_dtypes(include=[np.number]).columns.tolist()
    for col in numeric_cols[:5]:
        if col in first.index and col in last.index:
            start_val = safe_float(first[col])
            end_val = safe_float(last[col])
            avg_val = safe_float(model_df[col].mean())

            facts[f"{col}_start"] = (
                fmt_money(start_val) if start_val >= 100 else f"{start_val:.2f}"
            )
            facts[f"{col}_end"] = (
                fmt_money(end_val) if end_val >= 100 else f"{end_val:.2f}"
            )
            facts[f"{col}_change_pct"] = fmt_pct(delta(start_val, end_val))
            facts[f"{col}_avg"] = (
                fmt_money(avg_val) if avg_val >= 100 else f"{avg_val:.2f}"
            )

    return facts
