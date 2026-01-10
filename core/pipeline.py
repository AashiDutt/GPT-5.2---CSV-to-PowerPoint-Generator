"""Main pipeline orchestration."""

import json
import os
from pathlib import Path

from dotenv import load_dotenv

from .csv_parser import load_and_validate_csv
from .data_processor import compute_facts, compute_model_df
from .excel_builder import (
    add_charts_to_workbook,
    build_allowed_ranges,
    build_workbook_base,
)
from .llm_client import generate_plan_with_llm
from .models import RunOutputs
from .pptx_builder import build_pptx


def run_pipeline(
    csv_path: str,
    goal: str,
    outdir: str,
    model: str,
    num_slides: int,
    num_charts: int,
) -> RunOutputs:
    """
    Run the complete pipeline from CSV to PowerPoint.

    Args:
        csv_path: Path to input CSV file
        goal: User's goal for the presentation
        outdir: Output directory for generated files
        model: LLM model identifier
        num_slides: Number of slides to generate
        num_charts: Number of charts to generate

    Returns:
        RunOutputs with paths to generated files and logs

    Raises:
        RuntimeError: If API keys are missing
    """
    # Load environment and validate API keys
    load_dotenv()
    api_key = _get_api_key(model)

    # Setup output directory
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    xlsx_path = str(out / "investor_update.xlsx")
    pptx_path = str(out / "investor_update.pptx")
    plan_path = str(out / "plan.json")

    # Load and process data
    raw_df = load_and_validate_csv(csv_path)
    model_df = compute_model_df(raw_df)

    # Build Excel workbook base
    xlsx_path, row_end = build_workbook_base(raw_df, model_df, xlsx_path)
    allowed_ranges = build_allowed_ranges(model_df, row_end)
    facts = compute_facts(model_df)

    # Generate plan with LLM
    plan = generate_plan_with_llm(
        api_key=api_key,
        model=model,
        goal=goal,
        allowed_ranges=allowed_ranges,
        facts=facts,
        num_slides=num_slides,
        num_charts=num_charts,
    )

    # Save plan
    with open(plan_path, "w", encoding="utf-8") as f:
        json.dump(plan.model_dump(), f, indent=2)

    # Add charts to Excel
    add_charts_to_workbook(xlsx_path, plan.charts, allowed_ranges)

    # Build PowerPoint
    build_pptx(pptx_path, model_df, plan)

    # Generate logs
    logs = (
        f"CSV rows: {len(raw_df)}\n"
        f"Excel: {xlsx_path}\n"
        f"PPTX:  {pptx_path}\n"
        f"Plan:  {plan_path}\n"
        f"Facts used: {facts}\n"
    )

    return RunOutputs(
        xlsx_path=xlsx_path, pptx_path=pptx_path, plan_path=plan_path, logs=logs
    )


def _get_api_key(model: str) -> str:
    """
    Get API key based on model.

    Args:
        model: Model identifier

    Returns:
        API key

    Raises:
        RuntimeError: If required API key is missing
    """
    openai_key = os.getenv("OPENAI_API_KEY")
    openrouter_key = os.getenv("OPENROUTER_API_KEY")

    if "/" in model or openrouter_key:
        api_key = openrouter_key
        if not api_key:
            raise RuntimeError(
                "Missing OPENROUTER_API_KEY (required for OpenRouter models)"
            )
    elif openai_key:
        api_key = openai_key
    else:
        raise RuntimeError(
            "Missing API key. Set either OPENAI_API_KEY or OPENROUTER_API_KEY"
        )

    return api_key
