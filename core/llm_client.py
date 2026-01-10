"""LLM API client for generating artifact plans."""

import json
import os
from typing import Dict, Optional

import requests
from pydantic import ValidationError

from .models import ArtifactPlan


def chat_json_schema(
    model: str,
    messages: list,
    json_schema: dict,
    api_key: str,
    temperature: float = 0.2,
    max_tokens: int = 6000,
    timeout_s: int = 120,
    api_provider: Optional[str] = None,
) -> dict:
    """
    Call LLM API with JSON schema response format.

    Args:
        model: Model identifier
        messages: List of chat messages
        json_schema: JSON schema for structured output
        api_key: API key for authentication
        temperature: Sampling temperature
        max_tokens: Maximum tokens in response
        timeout_s: Request timeout in seconds
        api_provider: Optional provider override ("openai" or "openrouter")

    Returns:
        Parsed JSON response

    Raises:
        RuntimeError: If API call fails or response is invalid
    """
    # Determine API provider
    if api_provider is None:
        if "/" in model:
            api_provider = "openrouter"
        elif os.getenv("OPENAI_API_KEY") and api_key == os.getenv("OPENAI_API_KEY"):
            api_provider = "openai"
        elif (
            os.getenv("OPENROUTER_API_KEY")
            and api_key == os.getenv("OPENROUTER_API_KEY")
        ):
            api_provider = "openrouter"
        else:
            api_provider = "openrouter"

    # Configure endpoint and headers
    if api_provider == "openai":
        url = "https://api.openai.com/v1/chat/completions"
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        }
        if "/" in model:
            model = model.split("/", 1)[1]
    else:  # openrouter
        url = "https://openrouter.ai/api/v1/chat/completions"
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        }
        if os.getenv("OPENROUTER_SITE_URL"):
            headers["HTTP-Referer"] = os.getenv("OPENROUTER_SITE_URL")
        if os.getenv("OPENROUTER_APP_NAME"):
            headers["X-Title"] = os.getenv("OPENROUTER_APP_NAME")

    # Build request payload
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

    # Make API call
    r = requests.post(url, headers=headers, data=json.dumps(payload), timeout=timeout_s)
    r.raise_for_status()
    data = r.json()

    # Check for errors
    if "error" in data:
        provider_name = "OpenAI" if api_provider == "openai" else "OpenRouter"
        raise RuntimeError(f"{provider_name} error: {data['error']}")

    finish_reason = data["choices"][0].get("finish_reason")
    if finish_reason == "length":
        raise RuntimeError(
            "Model output truncated (max_tokens). Increase max_tokens or reduce schema size."
        )

    # Parse response
    content = data["choices"][0]["message"]["content"]
    if isinstance(content, dict):
        return content

    try:
        return json.loads(content)
    except json.JSONDecodeError as e:
        preview = (content or "")[:800]
        raise RuntimeError(f"Failed to parse JSON. Preview:\n{preview}") from e


def generate_plan_with_llm(
    api_key: str,
    model: str,
    goal: str,
    allowed_ranges: Dict[str, str],
    facts: Dict[str, str],
    num_slides: int = 6,
    num_charts: int = 4,
) -> ArtifactPlan:
    """
    Generate artifact plan using LLM.

    Args:
        api_key: API key for authentication
        model: Model identifier
        goal: User's goal for the presentation
        allowed_ranges: Allowed Excel cell ranges for citations
        facts: Computed facts from the data
        num_slides: Number of slides to generate
        num_charts: Number of charts to generate

    Returns:
        Validated ArtifactPlan

    Raises:
        RuntimeError: If plan generation fails
    """
    plan_schema = _build_plan_schema()
    system_prompt = _build_system_prompt()
    user_prompt = _build_user_prompt(
        goal, num_charts, num_slides, facts, allowed_ranges
    )

    messages = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": user_prompt},
    ]

    # First attempt
    plan_json = chat_json_schema(
        model=model,
        messages=messages,
        json_schema=plan_schema,
        api_key=api_key,
        temperature=0.2,
        max_tokens=6000,
    )

    try:
        plan = ArtifactPlan.model_validate(plan_json)
        _validate_plan(plan, allowed_ranges)

        if len(plan.slides) != num_slides:
            raise ValueError(f"Expected {num_slides} slides, got {len(plan.slides)}")
        if len(plan.charts) != num_charts:
            raise ValueError(f"Expected {num_charts} charts, got {len(plan.charts)}")

        return plan

    except (ValidationError, ValueError) as e:
        # Retry with repair prompt
        repair = messages + [
            {"role": "assistant", "content": json.dumps(plan_json)},
            {
                "role": "user",
                "content": f"Fix JSON to satisfy schema + rules. Error:\n{str(e)}",
            },
        ]

        plan_json = chat_json_schema(
            model=model,
            messages=repair,
            json_schema=plan_schema,
            api_key=api_key,
            temperature=0.0,
            max_tokens=6000,
        )

        plan = ArtifactPlan.model_validate(plan_json)
        _validate_plan(plan, allowed_ranges)

        if len(plan.slides) != num_slides or len(plan.charts) != num_charts:
            raise RuntimeError(
                "Plan repaired but counts still wrong. Tighten prompt or increase max_tokens."
            )

        return plan


def _build_plan_schema() -> dict:
    """Build JSON schema for artifact plan."""
    return {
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


def _build_system_prompt() -> str:
    """Build system prompt for LLM."""
    return (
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


def _build_user_prompt(
    goal: str,
    num_charts: int,
    num_slides: int,
    facts: Dict[str, str],
    allowed_ranges: Dict[str, str],
) -> str:
    """Build user prompt for LLM."""
    return (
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


def _validate_plan(plan: ArtifactPlan, allowed_ranges: Dict[str, str]) -> None:
    """
    Validate artifact plan.

    Args:
        plan: Artifact plan to validate
        allowed_ranges: Allowed Excel cell ranges

    Raises:
        ValueError: If validation fails
    """
    allowed_set = set(allowed_ranges.values())
    chart_ids = {c.id for c in plan.charts}

    # Check for duplicate chart IDs
    if len(chart_ids) != len(plan.charts):
        raise ValueError("Duplicate chart ids in plan.")

    # Validate slide chart references
    for s in plan.slides:
        if s.chart_id and s.chart_id not in chart_ids:
            raise ValueError(f"Slide references unknown chart_id: {s.chart_id}")

    # Validate citations
    for s in plan.slides:
        for b in s.bullets:
            for c in b.citations:
                if c not in allowed_set:
                    raise ValueError(f"Citation not in allowed set: {c}")

    # Validate chart metrics
    allowed_metrics = set(allowed_ranges.keys())
    for c in plan.charts:
        # x_metric validation is lenient (will be handled at runtime)
        if c.x_metric not in allowed_metrics:
            pass
        for s in c.series:
            if s.metric not in allowed_metrics:
                raise ValueError(f"Unknown series metric: {s.metric}")
