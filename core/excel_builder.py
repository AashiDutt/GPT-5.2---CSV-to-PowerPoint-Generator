"""Excel workbook generation."""

import re
from typing import Dict, List, Tuple

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import ChartSpec
from .utils import (
    CHART_COLORS,
    DATE_KEYWORDS,
    is_money_column,
    is_percentage_column,
)


def autosize_columns(ws, max_width: int = 45):
    """Automatically resize columns based on content."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is None:
                continue
            max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


def build_workbook_base(
    raw_df: pd.DataFrame, model_df: pd.DataFrame, out_xlsx: str
) -> Tuple[str, int]:
    """
    Create base Excel workbook with Raw and Model sheets.

    Args:
        raw_df: Original DataFrame from CSV
        model_df: Processed DataFrame with computed columns
        out_xlsx: Output path for Excel file

    Returns:
        Tuple of (output path, last row number in data)
    """
    wb = Workbook()
    wb.remove(wb.active)

    # Style definitions
    header_fill = PatternFill("solid", fgColor="F2F2F2")
    header_font = Font(bold=True)

    # Create Raw sheet
    ws_raw = wb.create_sheet("Raw")
    _populate_sheet(ws_raw, raw_df, header_font, header_fill)
    ws_raw.freeze_panes = "A2"
    autosize_columns(ws_raw)

    row_end = 1 + len(raw_df)

    # Create Model sheet
    ws_model = wb.create_sheet("Model")
    _populate_sheet(ws_model, model_df, header_font, header_fill)
    ws_model.freeze_panes = "A2"
    autosize_columns(ws_model)

    # Apply number formatting
    _apply_number_formatting(ws_model, model_df, row_end)

    # Create Charts sheet
    ws_charts = wb.create_sheet("Charts")
    ws_charts["A1"] = "Charts"
    ws_charts["A1"].font = Font(bold=True)

    wb.save(out_xlsx)
    return out_xlsx, row_end


def _populate_sheet(ws, df: pd.DataFrame, header_font: Font, header_fill: PatternFill):
    """Populate worksheet with DataFrame data."""
    # Add headers
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=1, column=j, value=col)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    # Add data
    for i, row in enumerate(df.itertuples(index=False), start=2):
        for j, val in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=val)


def _apply_number_formatting(ws, model_df: pd.DataFrame, row_end: int):
    """Apply appropriate number formatting to columns."""
    col_index = {name: idx + 1 for idx, name in enumerate(model_df.columns)}

    for col_name, col_idx in col_index.items():
        col_lower = col_name.lower()
        is_money = is_money_column(col_name)
        is_pct = is_percentage_column(col_name)
        is_large_number = False

        # Check if column has large numeric values
        if col_name in model_df.columns:
            sample_vals = model_df[col_name].dropna()
            if len(sample_vals) > 0 and pd.api.types.is_numeric_dtype(sample_vals):
                max_val = abs(sample_vals.max())
                is_large_number = max_val > 1000

        # Apply formatting
        for r in range(2, row_end + 1):
            if is_money or is_large_number:
                ws.cell(row=r, column=col_idx).number_format = "$#,##0"
            elif is_pct:
                ws.cell(row=r, column=col_idx).number_format = "0.0%"
            elif pd.api.types.is_numeric_dtype(model_df[col_name]):
                ws.cell(row=r, column=col_idx).number_format = "0.0"


def add_charts_to_workbook(
    xlsx_path: str, charts: List[ChartSpec], metric_to_range: Dict[str, str]
):
    """
    Add charts to the Charts sheet in the workbook.

    Args:
        xlsx_path: Path to the Excel file
        charts: List of chart specifications
        metric_to_range: Mapping of metric names to Excel ranges
    """
    wb = load_workbook(xlsx_path)
    ws_model = wb["Model"]
    ws_charts = wb["Charts"]

    # Build header map for column lookup
    header_map = {
        ws_model.cell(1, c).value: c for c in range(1, ws_model.max_column + 1)
    }

    def ref_from_metric(metric: str, row_start: int, row_end: int) -> Reference:
        """Create Excel reference from metric name."""
        if metric not in header_map:
            raise ValueError(f"Unknown metric in Model sheet: {metric}")
        col = header_map[metric]
        return Reference(
            ws_model, min_col=col, min_row=row_start, max_col=col, max_row=row_end
        )

    # Add each chart
    for ch in charts:
        chart = LineChart() if ch.kind == "line" else BarChart()
        chart.title = ch.title

        # Determine x-axis metric
        x_metric = ch.x_metric
        if x_metric not in header_map:
            # Fall back to date column or first column
            date_cols = [
                col
                for col in header_map.keys()
                if col and any(kw in str(col).lower() for kw in DATE_KEYWORDS)
            ]
            if date_cols:
                x_metric = date_cols[0]
            else:
                x_metric = list(header_map.keys())[0] if header_map else "month"

        # Set categories
        x_ref = ref_from_metric(x_metric, 2, ws_model.max_row)
        chart.set_categories(x_ref)

        # Add series
        for i, s in enumerate(ch.series):
            y_ref = ref_from_metric(s.metric, 2, ws_model.max_row)
            chart.add_data(y_ref, titles_from_data=False)
            chart.series[-1].title = SeriesLabel(v=s.name)
            series = chart.series[-1]

            # Apply colors
            color_hex = CHART_COLORS[i % len(CHART_COLORS)]
            try:
                if ch.kind == "line":
                    series.graphicalProperties.line.solidFill = color_hex
                    series.graphicalProperties.line.width = 30000
                else:
                    series.graphicalProperties.solidFill = color_hex
            except AttributeError:
                pass

        # Determine chart anchor position
        anchor = ch.anchor.strip()
        if "!" in anchor:
            anchor = anchor.split("!")[-1]
        if anchor and anchor.isalpha():
            anchor = f"{anchor}2"
        if not re.match(r"^[A-Z]+[0-9]+$", anchor):
            chart_idx = next((i for i, c in enumerate(charts) if c.id == ch.id), 0)
            row = 2 + (chart_idx * 18)
            anchor = f"A{row}"

        ws_charts.add_chart(chart, anchor)

    wb.save(xlsx_path)


def build_allowed_ranges(model_df: pd.DataFrame, row_end: int) -> Dict[str, str]:
    """
    Build mapping of metric names to Excel cell ranges.

    Args:
        model_df: Processed DataFrame
        row_end: Last row number containing data

    Returns:
        Dictionary mapping column names to Excel ranges
    """
    ranges = {}
    for i, col in enumerate(model_df.columns, start=1):
        col_letter = get_column_letter(i)
        ranges[col] = f"Model!{col_letter}2:{col_letter}{row_end}"
    return ranges
