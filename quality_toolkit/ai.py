"""Optional, explicitly opted-in aggregate-only AI commentary."""
from __future__ import annotations

import json
import os

from .core import Semester


def aggregate_payload(semesters: tuple[Semester, ...], minimum_courses: int = 3) -> list[dict]:
    """No course codes, question text, source paths or individual responses.

    Suppress semester-level means with fewer than minimum_courses evaluated
    courses. Suppression is a demonstration safeguard, not anonymisation proof.
    """
    return [{"semester": s.name, "courses_included": len(s.courses),
             "evaluated_courses": s.evaluated_courses,
             "mean": round(s.score, 2) if s.evaluated_courses >= minimum_courses and s.score is not None else None}
            for s in semesters]


def generate_commentary(semesters: tuple[Semester, ...], *, model: str | None = None) -> str:
    """Only call after explicit user consent to send the aggregate payload."""
    if not os.getenv("OPENAI_API_KEY"):
        raise ValueError("OPENAI_API_KEY is required for optional AI commentary")
    model = model or os.getenv("OPENAI_MODEL")
    if not model:
        raise ValueError("Set OPENAI_MODEL or supply --model for optional AI commentary")
    try:
        from openai import OpenAI
    except ImportError as exc:
        raise RuntimeError("Install the optional AI dependency: pip install '.[ai]'") from exc
    response = OpenAI().responses.create(
        model=model,
        input=[
            {"role": "system", "content": "Write a brief, cautious summary of the supplied aggregate course evaluation data. Do not invent causes, infer individual performance, or imply representativeness. Null means suppressed or missing, never zero. Note that course means are equally weighted. Output plain text only."},
            {"role": "user", "content": json.dumps(aggregate_payload(semesters))}
        ],
        store=False,
    )
    text = (response.output_text or "").strip()
    if not text:
        raise RuntimeError("The AI returned no commentary")
    return text
