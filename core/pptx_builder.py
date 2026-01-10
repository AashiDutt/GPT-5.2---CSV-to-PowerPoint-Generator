"""PowerPoint presentation generation."""

from typing import List

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt

from .models import ArtifactPlan, ChartSpec, SlideBullet
from .utils import CHART_COLORS, find_date_columns, safe_float


def build_pptx(out_pptx: str, model_df: pd.DataFrame, plan: ArtifactPlan):
    """
    Generate PowerPoint presentation from data and plan.

    Args:
        out_pptx: Output path for PowerPoint file
        model_df: Processed DataFrame with computed columns
        plan: Artifact plan with chart and slide specifications
    """
    prs = Presentation()
    blank = prs.slide_layouts[6]
    chart_by_id = {c.id: c for c in plan.charts}

    for s in plan.slides:
        slide = prs.slides.add_slide(blank)
        add_title(slide, s.title)

        has_chart = bool(s.chart_id and s.chart_id in chart_by_id)

        if has_chart:
            # Slide with chart on right, bullets on left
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
                model_df,
                chart_by_id[s.chart_id],
                left=Inches(5.2),
                top=Inches(1.0),
                width=Inches(4.5),
                height=Inches(5.5),
            )
        else:
            # Slide with bullets only (full width)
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


def add_title(slide, title: str):
    """Add title to slide."""
    box = slide.shapes.add_textbox(
        Inches(0.5), Inches(0.2), Inches(9.0), Inches(0.6)
    )
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True


def add_bullets(slide, bullets: List[SlideBullet], left, top, width, height):
    """Add bullet points to slide."""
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
    """Add sources footer to slide."""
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
    box = slide.shapes.add_textbox(
        Inches(0.5), Inches(6.8), Inches(9.0), Inches(0.4)
    )
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(9)
    p.font.italic = True


def add_chart(
    slide, model_df: pd.DataFrame, chart_spec: ChartSpec, left, top, width, height
):
    """Add chart to slide."""
    # Determine x-axis column
    date_cols = find_date_columns(model_df.columns.tolist())
    x_col = date_cols[0] if date_cols else model_df.columns[0]

    # Prepare chart data
    categories = model_df[x_col].astype(str).tolist()
    chart_data = CategoryChartData()
    chart_data.categories = categories

    for s in chart_spec.series:
        values = model_df[s.metric].apply(safe_float).tolist()
        chart_data.add_series(s.name, values)

    # Create chart
    chart_type = (
        XL_CHART_TYPE.LINE if chart_spec.kind == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED
    )
    graphic_frame = slide.shapes.add_chart(
        chart_type, left, top, width, height, chart_data
    )
    chart = graphic_frame.chart

    # Configure chart
    chart.has_title = True
    chart.chart_title.text_frame.text = chart_spec.title
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False

    # Apply colors to series
    for i, series in enumerate(chart.series):
        color_hex = CHART_COLORS[i % len(CHART_COLORS)]
        color_rgb = RGBColor(
            int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
        )

        fill = series.format.fill
        fill.solid()
        fill.fore_color.rgb = color_rgb

        if chart_spec.kind == "line":
            line = series.format.line
            line.color.rgb = color_rgb
            line.width = Pt(3)
