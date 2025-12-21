import os
import re
import json
import math
import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Literal, Optional, Tuple

import requests
import pandas as pd
import numpy as np
from dotenv import load_dotenv
from pydantic import BaseModel, Field, ValidationError

import gradio as gr

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.series import SeriesLabel

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION


# -----------------------------
# 0) Constants / Validation
# -----------------------------
# No required columns - app works with any CSV

ChartKind = Literal["line", "bar"]

A1_RANGE_RE = re.compile(r"^(?P<sheet>[^!]+)!(?P<start>[A-Z]+[0-9]+)(:(?P<end>[A-Z]+[0-9]+))?$")


def safe_float(x) -> float:
    try:
        if x is None:
            return 0.0
        if isinstance(x, (int, float)):
            return float(x)
        return float(str(x).replace(",", "").replace("$", ""))
    except Exception:
        return 0.0


def fmt_money(v: float) -> str:
    sign = "-" if v < 0 else ""
    v = abs(v)
    if v >= 1_000_000:
        return f"{sign}${v/1_000_000:.2f}M"
    if v >= 1_000:
        return f"{sign}${v/1_000:.1f}K"
    return f"{sign}${v:.0f}"


def fmt_pct(v: float) -> str:
    if v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v))):
        return "n/a"
    return f"{v*100:.1f}%"


# -----------------------------
# 1) Structured plan schema (improved)
# -----------------------------
class ChartSeriesSpec(BaseModel):
    name: str
    metric: str  # e.g. "new_mrr", "gross_margin", "burn"


class ChartSpec(BaseModel):
    id: str
    kind: ChartKind
    title: str
    x_metric: str  # X-axis metric (usually date/time column like "month", "date", "period")
    series: List[ChartSeriesSpec]
    anchor: str  # Excel placement on Charts sheet, e.g. "A2"


class SlideBullet(BaseModel):
    text: str
    citations: List[str] = Field(min_length=1, max_length=4)


class SlideSpec(BaseModel):
    title: str
    chart_id: Optional[str] = None
    bullets: List[SlideBullet] = Field(min_length=2, max_length=4)


class ArtifactPlan(BaseModel):
    charts: List[ChartSpec] = Field(min_length=3, max_length=6)
    slides: List[SlideSpec] = Field(min_length=4, max_length=10)


# -----------------------------
# 2) OpenRouter call (JSON Schema strict)
# -----------------------------
def openrouter_chat_json_schema(
    model: str,
    messages: list,
    json_schema: dict,
    api_key: str,
    temperature: float = 0.2,
    max_tokens: int = 6000,
    timeout_s: int = 120,
) -> dict:
    """
    OpenRouter is OpenAI-compatible:
      POST https://openrouter.ai/api/v1/chat/completions
      Authorization: Bearer <key>
    Optional headers: HTTP-Referer, X-Title
    """
    url = "https://openrouter.ai/api/v1/chat/completions"
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }

    # optional attribution headers
    if os.getenv("OPENROUTER_SITE_URL"):
        headers["HTTP-Referer"] = os.getenv("OPENROUTER_SITE_URL")
    if os.getenv("OPENROUTER_APP_NAME"):
        headers["X-Title"] = os.getenv("OPENROUTER_APP_NAME")

    payload = {
        "model": model,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": max_tokens,
        "response_format": {
            "type": "json_schema",
            "json_schema": {
                "name": "artifact_plan",
                "strict": True,
                "schema": json_schema,
            },
        },
    }

    r = requests.post(url, headers=headers, data=json.dumps(payload), timeout=timeout_s)
    r.raise_for_status()
    data = r.json()

    if "error" in data:
        raise RuntimeError(f"OpenRouter error: {data['error']}")

    finish_reason = data["choices"][0].get("finish_reason")
    if finish_reason == "length":
        raise RuntimeError("Model output truncated (max_tokens). Increase max_tokens or reduce schema size.")

    content = data["choices"][0]["message"]["content"]

    if isinstance(content, dict):
        return content

    try:
        return json.loads(content)
    except json.JSONDecodeError as e:
        preview = (content or "")[:800]
        raise RuntimeError(f"Failed to parse JSON. Preview:\n{preview}") from e


# -----------------------------
# 3) Data prep (compute Model in pandas)
# -----------------------------
def load_and_validate_csv(csv_path: str) -> pd.DataFrame:
    """Load CSV and auto-detect structure. Works with any CSV."""
    df = pd.read_csv(csv_path)
    
    if len(df) == 0:
        raise ValueError("CSV is empty")
    
    if len(df.columns) == 0:
        raise ValueError("CSV has no columns")
    
    # Auto-detect date/time column (common names)
    date_cols = [c for c in df.columns if any(x in c.lower() for x in ['date', 'time', 'month', 'year', 'period', 'week'])]
    if date_cols:
        # Use first date column as index/identifier
        date_col = date_cols[0]
        df[date_col] = df[date_col].astype(str)
    
    # Auto-convert numeric columns
    for col in df.columns:
        if col not in date_cols:  # Don't convert date columns
            try:
                df[col] = pd.to_numeric(df[col])
                # Fill NaN with 0 for numeric columns
                if df[col].dtype in ['float64', 'int64']:
                    df[col] = df[col].fillna(0)
            except (ValueError, TypeError):
                # Keep as string if conversion fails
                pass
    
    return df


def compute_model_df(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Create model dataframe with all original columns plus computed metrics if applicable."""
    df = raw_df.copy()
    
    # Get numeric columns
    numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()
    
    # Try to compute common derived metrics if source columns exist
    # Net metrics (if we have positive and negative components)
    if "new_mrr" in df.columns and "churned_mrr" in df.columns:
        df["net_new_mrr"] = df["new_mrr"] - df["churned_mrr"]
    
    # Margin calculations (if revenue and cost columns exist)
    revenue_cols = [c for c in df.columns if any(x in c.lower() for x in ['revenue', 'mrr', 'income', 'sales'])]
    cost_cols = [c for c in df.columns if any(x in c.lower() for x in ['cost', 'cogs', 'expense'])]
    
    if revenue_cols and cost_cols:
        revenue = df[revenue_cols[0]]
        cost = df[cost_cols[0]]
        df["gross_margin"] = ((revenue - cost) / revenue.replace(0, pd.NA)).fillna(0)
    
    # Growth rates (for any numeric column)
    for col in numeric_cols[:5]:  # Limit to first 5 to avoid too many columns
        if col not in df.columns:
            continue
        # Calculate period-over-period change
        df[f"{col}_change"] = df[col].pct_change().fillna(0)
    
    # Keep all original columns plus computed ones
    return df


def compute_facts(model_df: pd.DataFrame) -> Dict[str, str]:
    """
    Generate facts from any CSV - works with any column structure.
    """
    def delta(a: float, b: float) -> float:
        return 0.0 if a == 0 else (b - a) / a
    
    if len(model_df) == 0:
        return {"error": "No data"}
    
    first = model_df.iloc[0]
    last = model_df.iloc[-1]
    
    # Get date/time column
    date_cols = [c for c in model_df.columns if any(x in c.lower() for x in ['date', 'time', 'month', 'year', 'period', 'week'])]
    period_col = date_cols[0] if date_cols else model_df.columns[0]
    
    facts = {
        "period": f"{first[period_col]} → {last[period_col]}",
        "row_count": len(model_df),
        "column_count": len(model_df.columns),
    }
    
    # Get numeric columns and compute stats
    numeric_cols = model_df.select_dtypes(include=[np.number]).columns.tolist()
    
    # Add stats for first few numeric columns
    for i, col in enumerate(numeric_cols[:5]):
        if col in first.index and col in last.index:
            start_val = safe_float(first[col])
            end_val = safe_float(last[col])
            avg_val = safe_float(model_df[col].mean())
            
            facts[f"{col}_start"] = fmt_money(start_val) if start_val >= 100 else f"{start_val:.2f}"
            facts[f"{col}_end"] = fmt_money(end_val) if end_val >= 100 else f"{end_val:.2f}"
            facts[f"{col}_change_pct"] = fmt_pct(delta(start_val, end_val))
            facts[f"{col}_avg"] = fmt_money(avg_val) if avg_val >= 100 else f"{avg_val:.2f}"
    
    return facts


# -----------------------------
# 4) Excel builder (values, not formulas)
# -----------------------------
def autosize_columns(ws, max_width: int = 45):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is None:
                continue
            max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


def build_workbook_base(raw_df: pd.DataFrame, model_df: pd.DataFrame, out_xlsx: str) -> Tuple[str, int]:
    wb = Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="F2F2F2")
    header_font = Font(bold=True)

    # Raw
    ws_raw = wb.create_sheet("Raw")
    for j, col in enumerate(raw_df.columns, start=1):
        c = ws_raw.cell(row=1, column=j, value=col)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i, row in enumerate(raw_df.itertuples(index=False), start=2):
        for j, val in enumerate(row, start=1):
            ws_raw.cell(row=i, column=j, value=val)

    ws_raw.freeze_panes = "A2"
    autosize_columns(ws_raw)

    row_end = 1 + len(raw_df)

    # Model (computed values)
    ws_model = wb.create_sheet("Model")
    for j, col in enumerate(model_df.columns, start=1):
        c = ws_model.cell(row=1, column=j, value=col)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i, row in enumerate(model_df.itertuples(index=False), start=2):
        for j, val in enumerate(row, start=1):
            ws_model.cell(row=i, column=j, value=val)

    ws_model.freeze_panes = "A2"
    autosize_columns(ws_model)

    # Auto-format columns based on names and values
    col_index = {name: idx + 1 for idx, name in enumerate(model_df.columns)}
    
    # Detect money columns (common names)
    money_keywords = ['mrr', 'revenue', 'income', 'sales', 'cost', 'expense', 'cash', 'balance', 'burn', 'price', 'amount', 'fee']
    pct_keywords = ['margin', 'rate', 'ratio', 'pct', 'percent', 'change', 'growth']
    
    for col_name, col_idx in col_index.items():
        col_lower = col_name.lower()
        is_money = any(kw in col_lower for kw in money_keywords)
        is_pct = any(kw in col_lower for kw in pct_keywords) or 'margin' in col_lower
        
        # Check if values look like money (large numbers)
        is_large_number = False
        if col_name in model_df.columns:
            sample_vals = model_df[col_name].dropna()
            if len(sample_vals) > 0 and pd.api.types.is_numeric_dtype(sample_vals):
                max_val = abs(sample_vals.max())
                is_large_number = max_val > 1000
        
        for r in range(2, row_end + 1):
            if is_money or is_large_number:
                ws_model.cell(row=r, column=col_idx).number_format = "$#,##0"
            elif is_pct:
                ws_model.cell(row=r, column=col_idx).number_format = "0.0%"
            elif pd.api.types.is_numeric_dtype(model_df[col_name]):
                ws_model.cell(row=r, column=col_idx).number_format = "0.0"

    # Charts sheet placeholder
    ws_charts = wb.create_sheet("Charts")
    ws_charts["A1"] = "Charts"
    ws_charts["A1"].font = Font(bold=True)

    wb.save(out_xlsx)
    return out_xlsx, row_end


# -----------------------------
# 5) Build Excel charts (openpyxl)
# -----------------------------
def parse_a1_range(s: str) -> Tuple[str, str, str]:
    """
    Returns (sheet, start_cell, end_cell)
    """
    m = A1_RANGE_RE.match(s.strip())
    if not m:
        raise ValueError(f"Invalid A1 range: {s}")
    sheet = m.group("sheet").strip()
    start = m.group("start")
    end = m.group("end") or start
    return sheet, start, end


def add_charts_to_workbook(xlsx_path: str, charts: List[ChartSpec], metric_to_range: Dict[str, str]):
    from openpyxl import load_workbook
    wb = load_workbook(xlsx_path)
    ws_model = wb["Model"]
    ws_charts = wb["Charts"]

    # Map Model columns by header
    header_map = {ws_model.cell(1, c).value: c for c in range(1, ws_model.max_column + 1)}

    def ref_from_metric(metric: str, row_start: int, row_end: int) -> Reference:
        if metric not in header_map:
            raise ValueError(f"Unknown metric in Model sheet: {metric}")
        col = header_map[metric]
        return Reference(ws_model, min_col=col, min_row=row_start, max_col=col, max_row=row_end)

    for ch in charts:
        chart = LineChart() if ch.kind == "line" else BarChart()
        chart.title = ch.title

        # Use the chart's specified x_metric (or auto-detect if not found)
        x_metric = ch.x_metric
        if x_metric not in header_map:
            # Auto-detect date/time column
            date_keywords = ['date', 'time', 'month', 'year', 'period', 'week']
            date_cols = [col for col in header_map.keys() if col and any(kw in str(col).lower() for kw in date_keywords)]
            if date_cols:
                x_metric = date_cols[0]
            else:
                # Fallback to first column
                x_metric = list(header_map.keys())[0] if header_map else "month"
        
        x_ref = ref_from_metric(x_metric, 2, ws_model.max_row)
        
        # categories
        chart.set_categories(x_ref)

        # series (values from metrics)
        # Chart colors: #01ef63 (green) and #203147 (blue)
        chart_colors = ["01EF63", "203147"]  # Hex without #
        
        for i, s in enumerate(ch.series):
            y_ref = ref_from_metric(s.metric, 2, ws_model.max_row)
            chart.add_data(y_ref, titles_from_data=False)
            chart.series[-1].title = SeriesLabel(v=s.name)
            
            # Apply color to series
            series = chart.series[-1]
            color_hex = chart_colors[i % len(chart_colors)]
            
            # Set color based on chart type
            try:
                if ch.kind == "line":
                    # For line charts: set line color
                    series.graphicalProperties.line.solidFill = color_hex
                    series.graphicalProperties.line.width = 30000  # 3pt line
                else:
                    # For bar charts: set fill color
                    series.graphicalProperties.solidFill = color_hex
            except AttributeError:
                # If graphicalProperties not available, skip color setting
                pass

        # Normalize anchor - remove sheet reference if present, ensure it's a valid cell
        anchor = ch.anchor.strip()
        # Remove sheet reference like "CHARTS!A" -> "A" or "CHARTS!A2" -> "A2"
        if "!" in anchor:
            anchor = anchor.split("!")[-1]
        # If it's just a column (like "A"), add row 2
        if anchor and anchor.isalpha():
            anchor = f"{anchor}2"
        # Validate it's a proper cell reference (e.g., "A2", "B20")
        if not re.match(r'^[A-Z]+[0-9]+$', anchor):
            # Fallback: use A2, A20, A38, etc. based on chart index
            chart_idx = next((i for i, c in enumerate(charts) if c.id == ch.id), 0)
            row = 2 + (chart_idx * 18)
            anchor = f"A{row}"
        
        ws_charts.add_chart(chart, anchor)

    wb.save(xlsx_path)


# -----------------------------
# 6) Build PPTX (python-pptx) - better layout + footnote sources
# -----------------------------
def build_pptx(out_pptx: str, model_df: pd.DataFrame, plan: ArtifactPlan):
    prs = Presentation()
    blank = prs.slide_layouts[6]

    chart_by_id = {c.id: c for c in plan.charts}

    def add_title(slide, title: str):
        # Standard slide is 10" wide, keep title within bounds
        box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9.0), Inches(0.6))
        tf = box.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(32)
        p.font.bold = True

    def add_bullets(slide, bullets: List[SlideBullet], left, top, width, height):
        box = slide.shapes.add_textbox(left, top, width, height)
        tf = box.text_frame
        tf.word_wrap = True
        tf.clear()

        for i, b in enumerate(bullets):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = b.text
            p.font.size = Pt(18)
            p.level = 0
            p.space_before = Pt(4)
            p.space_after = Pt(8)

    def add_sources_footer(slide, bullets: List[SlideBullet]):
        # de-dup citations for the slide footer
        sources = []
        seen = set()
        for b in bullets:
            for c in b.citations:
                if c not in seen:
                    seen.add(c)
                    sources.append(c)
        if not sources:
            return

        text = "Sources: " + "; ".join(sources)
        # Footer at bottom: 7.5" total height, footer at 6.8" with 0.4" height = 7.2" (safe margin)
        box = slide.shapes.add_textbox(Inches(0.5), Inches(6.8), Inches(9.0), Inches(0.4))
        tf = box.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(9)
        p.font.italic = True

    def add_chart(slide, chart_spec: ChartSpec, left, top, width, height):
        # categories - find date/time column or use first column
        date_cols = [c for c in model_df.columns if any(x in c.lower() for x in ['date', 'time', 'month', 'year', 'period', 'week'])]
        x_col = date_cols[0] if date_cols else model_df.columns[0]
        categories = model_df[x_col].astype(str).tolist()

        chart_data = CategoryChartData()
        chart_data.categories = categories

        # Chart colors: #01ef63 (green) and #203147 (blue)
        chart_colors = ["01EF63", "203147"]
        
        for i, s in enumerate(chart_spec.series):
            values = model_df[s.metric].apply(safe_float).tolist()
            chart_data.add_series(s.name, values)

        chart_type = XL_CHART_TYPE.LINE if chart_spec.kind == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED

        graphic_frame = slide.shapes.add_chart(chart_type, left, top, width, height, chart_data)
        chart = graphic_frame.chart

        chart.has_title = True
        chart.chart_title.text_frame.text = chart_spec.title

        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        
        # Apply colors to series
        from pptx.dml.color import RGBColor
        for i, series in enumerate(chart.series):
            color_hex = chart_colors[i % len(chart_colors)]
            # Convert hex to RGB
            color_rgb = RGBColor(
                int(color_hex[0:2], 16),
                int(color_hex[2:4], 16),
                int(color_hex[4:6], 16)
            )
            # Apply to series fill (for bars) or line (for lines)
            fill = series.format.fill
            fill.solid()
            fill.fore_color.rgb = color_rgb
            
            # For line charts, also set line color
            if chart_spec.kind == "line":
                line = series.format.line
                line.color.rgb = color_rgb
                line.width = Pt(3)

    # Slides
    for s in plan.slides:
        slide = prs.slides.add_slide(blank)
        add_title(slide, s.title)

        # layout
        has_chart = bool(s.chart_id and s.chart_id in chart_by_id)

        if has_chart:
            # Left bullets, right chart
            # Standard slide: 10" wide, 7.5" tall
            # Title takes ~0.8" from top, footer takes ~0.5" from bottom
            # Available: ~6.2" height, 9" width (with margins)
            add_bullets(
                slide,
                s.bullets,
                left=Inches(0.5),
                top=Inches(1.0),
                width=Inches(4.5),
                height=Inches(5.5),
            )
            add_chart(
                slide,
                chart_by_id[s.chart_id],
                left=Inches(5.2),
                top=Inches(1.0),
                width=Inches(4.5),
                height=Inches(5.5),
            )
        else:
            # full-width bullets
            add_bullets(
                slide,
                s.bullets,
                left=Inches(0.5),
                top=Inches(1.0),
                width=Inches(9.0),
                height=Inches(5.5),
            )

        add_sources_footer(slide, s.bullets)

    prs.save(out_pptx)


# -----------------------------
# 7) Plan generation (better prompt)
# -----------------------------
def build_allowed_ranges(model_df: pd.DataFrame, row_end: int) -> Dict[str, str]:
    """Build allowed ranges for any CSV - dynamically maps columns to Excel ranges."""
    from openpyxl.utils import get_column_letter
    
    ranges = {}
    for i, col in enumerate(model_df.columns, start=1):
        col_letter = get_column_letter(i)
        ranges[col] = f"Model!{col_letter}2:{col_letter}{row_end}"
    
    return ranges


def validate_plan(plan: ArtifactPlan, allowed_ranges: Dict[str, str]) -> None:
    allowed_set = set(allowed_ranges.values())

    chart_ids = {c.id for c in plan.charts}
    if len(chart_ids) != len(plan.charts):
        raise ValueError("Duplicate chart ids in plan.")

    # slide chart refs must exist
    for s in plan.slides:
        if s.chart_id and s.chart_id not in chart_ids:
            raise ValueError(f"Slide references unknown chart_id: {s.chart_id}")

    # citations must be from allowed ranges (exact match)
    for s in plan.slides:
        for b in s.bullets:
            for c in b.citations:
                if c not in allowed_set:
                    raise ValueError(f"Citation not in allowed set: {c}")

    # chart metrics must exist in allowed ranges keys
    allowed_metrics = set(allowed_ranges.keys())
    for c in plan.charts:
        # x_metric validation is lenient - will auto-detect if not found
        if c.x_metric not in allowed_metrics:
            # This is OK - will be auto-detected in add_charts_to_workbook
            pass
        for s in c.series:
            if s.metric not in allowed_metrics:
                raise ValueError(f"Unknown series metric: {s.metric}")


def generate_plan_with_llm(
    api_key: str,
    model: str,
    goal: str,
    allowed_ranges: Dict[str, str],
    facts: Dict[str, str],
    num_slides: int = 6,
    num_charts: int = 4,
) -> ArtifactPlan:
    # JSON Schema for strict decoding
    plan_schema = {
        "type": "object",
        "properties": {
            "charts": {
                "type": "array",
                "minItems": 3,
                "maxItems": 6,
                "items": {
                    "type": "object",
                    "properties": {
                        "id": {"type": "string"},
                        "kind": {"type": "string", "enum": ["line", "bar"]},
                        "title": {"type": "string"},
                        "x_metric": {"type": "string"},
                        "series": {
                            "type": "array",
                            "minItems": 1,
                            "maxItems": 3,
                            "items": {
                                "type": "object",
                                "properties": {
                                    "name": {"type": "string"},
                                    "metric": {"type": "string"},
                                },
                                "required": ["name", "metric"],
                                "additionalProperties": False,
                            },
                        },
                        "anchor": {"type": "string"},
                    },
                    "required": ["id", "kind", "title", "x_metric", "series", "anchor"],
                    "additionalProperties": False,
                },
            },
            "slides": {
                "type": "array",
                "minItems": 4,
                "maxItems": 10,
                "items": {
                    "type": "object",
                    "properties": {
                        "title": {"type": "string"},
                        "chart_id": {"type": ["string", "null"]},
                        "bullets": {
                            "type": "array",
                            "minItems": 2,
                            "maxItems": 4,
                            "items": {
                                "type": "object",
                                "properties": {
                                    "text": {"type": "string"},
                                    "citations": {
                                        "type": "array",
                                        "minItems": 1,
                                        "maxItems": 4,
                                        "items": {"type": "string"},
                                    },
                                },
                                "required": ["text", "citations"],
                                "additionalProperties": False,
                            },
                        },
                    },
                    "required": ["title", "chart_id", "bullets"],
                    "additionalProperties": False,
                },
            },
        },
        "required": ["charts", "slides"],
        "additionalProperties": False,
    }

    system = (
        "You produce investor-grade slides with traceability.\n"
        "Output MUST match the JSON schema exactly.\n"
        "Rules:\n"
        "1) Use ONLY the allowed citation ranges (exact strings).\n"
        "2) No generic filler. Every bullet must contain at least ONE number (e.g., $X, X%, X mo).\n"
        "3) Keep bullets short: <= 12 words.\n"
        "4) Prefer trends (start→end) or averages; avoid speculation.\n"
        "5) Provide exactly the requested number of charts and slides.\n"
        "6) Use chart_id to attach the correct chart to each slide.\n"
        "7) Chart anchors: Use cell references ONLY (e.g., 'A2', 'A20', 'A38'). Do NOT include sheet name like 'CHARTS!A'.\n"
    )

    user = (
        f"Goal: {goal}\n"
        f"Requested: {num_charts} charts and {num_slides} slides.\n\n"
        f"Facts (use these; do not invent):\n{json.dumps(facts, indent=2)}\n\n"
        f"Allowed citation ranges (use exact values only):\n{json.dumps(list(allowed_ranges.values()), indent=2)}\n\n"
        "Metric keys available for charts:\n"
        f"{json.dumps(list(allowed_ranges.keys()), indent=2)}\n\n"
        "Chart requirements:\n"
        "- x_metric: Use a date/time column (e.g., 'month', 'date', 'period', 'week') for the X-axis.\n"
        "  If no date column exists, use the first column from the available metrics.\n"
        "- Create meaningful charts based on available metrics in the data.\n"
        "- Focus on trends, comparisons, and key business metrics.\n"
        "- Chart colors: Use these specific shades for all chart series:\n"
        "  * Primary color: #01ef63 (bright green)\n"
        "  * Secondary color: #203147 (dark blue/navy)\n"
        "  * Alternate between these two colors for multiple series in the same chart.\n"
        "Slide requirements:\n"
        "- Create slides that tell a story with the available data.\n"
        "- Suggested structure: Overview, Key Metrics, Trends, Analysis, Summary, Next Steps.\n"
        "- Adapt slide titles and content to match the data domain (e.g., sales, marketing, operations, finance).\n"
    )

    messages = [{"role": "system", "content": system}, {"role": "user", "content": user}]

    plan_json = openrouter_chat_json_schema(
        model=model,
        messages=messages,
        json_schema=plan_schema,
        api_key=api_key,
        temperature=0.2,
        max_tokens=6000,
    )

    # Validate + repair once if needed
    try:
        plan = ArtifactPlan.model_validate(plan_json)
        validate_plan(plan, allowed_ranges)
        if len(plan.slides) != num_slides:
            raise ValueError(f"Expected {num_slides} slides, got {len(plan.slides)}")
        if len(plan.charts) != num_charts:
            raise ValueError(f"Expected {num_charts} charts, got {len(plan.charts)}")
        return plan

    except (ValidationError, ValueError) as e:
        repair = messages + [
            {"role": "assistant", "content": json.dumps(plan_json)},
            {"role": "user", "content": f"Fix JSON to satisfy schema + rules. Error:\n{str(e)}"},
        ]
        plan_json = openrouter_chat_json_schema(
            model=model,
            messages=repair,
            json_schema=plan_schema,
            api_key=api_key,
            temperature=0.0,
            max_tokens=6000,
        )
        plan = ArtifactPlan.model_validate(plan_json)
        validate_plan(plan, allowed_ranges)

        if len(plan.slides) != num_slides or len(plan.charts) != num_charts:
            raise RuntimeError("Plan repaired but counts still wrong. Tighten prompt or increase max_tokens.")

        return plan


# -----------------------------
# 8) End-to-end pipeline
# -----------------------------
@dataclass
class RunOutputs:
    xlsx_path: str
    pptx_path: str
    plan_path: str
    logs: str


def run_pipeline(csv_path: str, goal: str, outdir: str, model: str, num_slides: int, num_charts: int) -> RunOutputs:
    load_dotenv()
    api_key = os.getenv("OPENROUTER_API_KEY")
    if not api_key:
        raise RuntimeError("Missing OPENROUTER_API_KEY")

    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)

    xlsx_path = str(out / "investor_update.xlsx")
    pptx_path = str(out / "investor_update.pptx")
    plan_path = str(out / "plan.json")

    raw_df = load_and_validate_csv(csv_path)
    model_df = compute_model_df(raw_df)

    # Build workbook
    xlsx_path, row_end = build_workbook_base(raw_df, model_df, xlsx_path)

    # Allowed ranges and facts
    allowed_ranges = build_allowed_ranges(model_df, row_end)
    facts = compute_facts(model_df)

    # Plan
    plan = generate_plan_with_llm(
        api_key=api_key,
        model=model,
        goal=goal,
        allowed_ranges=allowed_ranges,
        facts=facts,
        num_slides=num_slides,
        num_charts=num_charts,
    )

    with open(plan_path, "w", encoding="utf-8") as f:
        json.dump(plan.model_dump(), f, indent=2)

    # Excel charts
    add_charts_to_workbook(xlsx_path, plan.charts, allowed_ranges)

    # PPTX
    build_pptx(pptx_path, model_df, plan)

    logs = (
        f"✅ CSV rows: {len(raw_df)}\n"
        f"✅ Excel: {xlsx_path}\n"
        f"✅ PPTX:  {pptx_path}\n"
        f"✅ Plan:  {plan_path}\n"
        f"Facts used: {facts}\n"
    )
    return RunOutputs(xlsx_path=xlsx_path, pptx_path=pptx_path, plan_path=plan_path, logs=logs)


# -----------------------------
# 9) Gradio UI (clean + tabs + downloads)
# -----------------------------
def gr_generate(file_obj, goal: str, model: str, slides_n: int, charts_n: int):
    if file_obj is None:
        raise gr.Error("Upload a CSV first.")

    csv_path = file_obj.name
    outdir = "out"
    outputs = run_pipeline(csv_path, goal, outdir, model, int(slides_n), int(charts_n))

    # Return paths for DownloadButton + JSON for viewer
    with open(outputs.plan_path, "r", encoding="utf-8") as f:
        plan_json = json.load(f)

    return outputs.xlsx_path, outputs.pptx_path, plan_json, outputs.logs


def build_ui():
    with gr.Blocks(theme=gr.themes.Soft()) as demo:
        gr.Markdown(
            "# 🚀 GPT-5.2 Structured Artifacts Demo\n"
            "Generate **publication-ready Excel + PowerPoint** from CSV, with **schema-locked plans** and **cell-range citations**.\n"
        )

        with gr.Row():
            with gr.Column(scale=5):
                csv_in = gr.File(label="Upload KPI CSV", file_types=[".csv"])
                goal = gr.Textbox(
                    label="Goal / Objective",
                    lines=3,
                    value="Create a 6-slide investor update. Focus on growth, retention, unit economics, and runway."
                )
                model = gr.Textbox(label="OpenRouter model", value="openai/gpt-5.2")

                with gr.Accordion("Advanced", open=False):
                    slides_n = gr.Slider(4, 10, value=6, step=1, label="Slides")
                    charts_n = gr.Slider(3, 6, value=4, step=1, label="Charts")

                run_btn = gr.Button("Generate Artifacts", variant="primary")

            with gr.Column(scale=7):
                with gr.Tab("Artifacts"):
                    xlsx_dl = gr.DownloadButton("Download Excel", visible=True)
                    pptx_dl = gr.DownloadButton("Download PowerPoint", visible=True)

                with gr.Tab("JSON Plan"):
                    plan_view = gr.JSON()

                with gr.Tab("Logs"):
                    logs = gr.Textbox(lines=14)

        run_btn.click(
            fn=gr_generate,
            inputs=[csv_in, goal, model, slides_n, charts_n],
            outputs=[xlsx_dl, pptx_dl, plan_view, logs],
        )

    return demo


# -----------------------------
# 10) CLI entry
# -----------------------------
def main_cli():
    load_dotenv()
    ap = argparse.ArgumentParser()
    ap.add_argument("--csv", required=True)
    ap.add_argument("--goal", required=True)
    ap.add_argument("--outdir", default="out")
    ap.add_argument("--model", default="openai/gpt-5.2")
    ap.add_argument("--slides", type=int, default=6)
    ap.add_argument("--charts", type=int, default=4)
    args = ap.parse_args()

    outputs = run_pipeline(args.csv, args.goal, args.outdir, args.model, args.slides, args.charts)
    print(outputs.logs)


if __name__ == "__main__":
    # If you want CLI: python app.py --csv kpis.csv --goal "..." ...
    # If you want UI:  python app.py  (just run and open Gradio)
    if os.environ.get("RUN_MODE", "").lower() == "cli":
        main_cli()
    else:
        demo = build_ui()
        demo.launch()
