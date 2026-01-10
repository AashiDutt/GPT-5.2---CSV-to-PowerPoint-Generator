"""CSV loading and validation."""

import pandas as pd

from .utils import find_date_columns


def load_and_validate_csv(csv_path: str) -> pd.DataFrame:
    """
    Load and validate a CSV file.

    Args:
        csv_path: Path to the CSV file

    Returns:
        Validated DataFrame with proper types

    Raises:
        ValueError: If CSV is empty or has no columns
    """
    df = pd.read_csv(csv_path)

    if len(df) == 0:
        raise ValueError("CSV is empty")
    if len(df.columns) == 0:
        raise ValueError("CSV has no columns")

    # Convert date columns to strings
    date_cols = find_date_columns(df.columns.tolist())
    if date_cols:
        date_col = date_cols[0]
        df[date_col] = df[date_col].astype(str)

    # Convert numeric columns and fill NaN values
    for col in df.columns:
        if col not in date_cols:
            try:
                df[col] = pd.to_numeric(df[col])
                if df[col].dtype in ["float64", "int64"]:
                    df[col] = df[col].fillna(0)
            except (ValueError, TypeError):
                pass

    return df
