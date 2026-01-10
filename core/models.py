"""Data models and type definitions."""

from dataclasses import dataclass
from typing import List, Literal, Optional

from pydantic import BaseModel, Field


ChartKind = Literal["line", "bar"]


class ChartSeriesSpec(BaseModel):
    """Specification for a chart series."""

    name: str
    metric: str


class ChartSpec(BaseModel):
    """Specification for a chart."""

    id: str
    kind: ChartKind
    title: str
    x_metric: str
    series: List[ChartSeriesSpec]
    anchor: str


class SlideBullet(BaseModel):
    """A bullet point on a slide with citations."""

    text: str
    citations: List[str] = Field(min_length=1, max_length=4)


class SlideSpec(BaseModel):
    """Specification for a slide."""

    title: str
    chart_id: Optional[str] = None
    bullets: List[SlideBullet] = Field(min_length=2, max_length=4)


class ArtifactPlan(BaseModel):
    """Complete plan for generating charts and slides."""

    charts: List[ChartSpec] = Field(min_length=3, max_length=6)
    slides: List[SlideSpec] = Field(min_length=4, max_length=10)


@dataclass
class RunOutputs:
    """Output paths from the pipeline."""

    xlsx_path: str
    pptx_path: str
    plan_path: str
    logs: str
