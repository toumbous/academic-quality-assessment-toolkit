"""Parse aggregate legacy course survey exports and calculate comparable means.

Adapted from the original MODIP automation's rating-block, multi-instructor,
semester aggregation and validation routines. No respondent-level data needed.
"""
from __future__ import annotations

import math
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from statistics import mean
from typing import Optional, Sequence

import openpyxl
import xlrd

SEMESTERS = ("Autumn", "Spring")
QUESTION_COUNT = 26
TEACHER_QUESTIONS = 12
# The original export skips non-rating field 17. Other schemas need adapters.
EXCLUDED_FIELDS = {17}
EXPECTED_FIELDS = tuple(i for i in range(1, 28) if i not in EXCLUDED_FIELDS)
HEADER = re.compile(r"^(?:statistics for field|στατιστικα πεδιου για)\s+(\d+)\b")
RATING = re.compile(r"^(\d+)\s*\(\s*\1\s*\)$")


class ExportError(ValueError):
    """Input is missing, inconsistent, or not a supported export layout."""


def normalize_text(value: object) -> str:
    """Case-fold and remove accents for recognition of legacy Greek labels."""
    return "".join(ch for ch in unicodedata.normalize("NFD", str(value).strip().casefold())
                   if unicodedata.category(ch) != "Mn")


def to_number(value: object) -> float:
    """Strict numeric conversion; unlike the legacy helper, invalid is an error."""
    if isinstance(value, bool):
        raise ExportError("Boolean is not a numeric survey count")
    if isinstance(value, str):
        value = value.strip().replace("\u00a0", "")
        if re.fullmatch(r"\d{1,3}(\.\d{3})*,\d+", value):
            value = value.replace(".", "").replace(",", ".")
        else:
            value = value.replace(",", ".")
    try:
        number = float(value)
    except (ValueError, TypeError) as exc:
        raise ExportError("Missing or non-numeric survey count") from exc
    if not math.isfinite(number):
        raise ExportError("Non-finite survey count")
    return number


def count_value(value: object) -> int:
    number = to_number(value)
    if number < 0 or not number.is_integer():
        raise ExportError("Survey counts must be non-negative integers")
    return int(number)


def normalize_6_to_5(mean6: float) -> float:
    """Linear endpoint-preserving conversion 1..6 to 1..5."""
    if not 1 <= mean6 <= 6:
        raise ExportError("Six-point mean outside 1..6")
    return 1.0 + (mean6 - 1.0) * (4.0 / 5.0)


def available_mean(values: Sequence[Optional[float]]) -> Optional[float]:
    """Average available measurements; None is missing, not a score of zero."""
    present = [v for v in values if v is not None]
    return mean(present) if present else None


@dataclass(frozen=True)
class Question:
    field: int
    label: str
    score: Optional[float]


@dataclass(frozen=True)
class Course:
    code: str
    participants: int
    questions: tuple[Question, ...]
    status: str
    layout: str

    @property
    def score(self) -> Optional[float]:
        return available_mean([q.score for q in self.questions])


@dataclass(frozen=True)
class Semester:
    name: str
    courses: tuple[Course, ...]

    @property
    def evaluated_courses(self) -> int:
        return sum(c.score is not None for c in self.courses)

    @property
    def responses(self) -> int:
        """Sum of course response counts, not a count of unique students."""
        return sum(c.participants for c in self.courses)

    @property
    def score(self) -> Optional[float]:
        # Original reporting convention: equal weight per evaluated course.
        return available_mean([c.score for c in self.courses])

    @property
    def question_means(self) -> tuple[Question, ...]:
        assessed = [c for c in self.courses if c.questions]
        if not assessed:
            return ()
        reference = assessed[0].questions
        signature = tuple((q.field, normalize_text(q.label)) for q in reference)
        for course in assessed[1:]:
            if tuple((q.field, normalize_text(q.label)) for q in course.questions) != signature:
                raise ExportError("Question signatures differ across courses; review export layouts")
        return tuple(Question(q.field, q.label,
                    available_mean([c.questions[i].score for c in assessed]))
                     for i, q in enumerate(reference))


def read_first_sheet(path: Path) -> list[list[object]]:
    """Read values only; no macros, embedded links, or execution of formulas."""
    if path.suffix.lower() == ".xls":
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            sheet = book.sheet_by_index(0)
            return [sheet.row_values(i) for i in range(sheet.nrows)]
        finally:
            book.release_resources()
    if path.suffix.lower() == ".xlsx":
        book = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            return [list(row) for row in book.worksheets[0].iter_rows(values_only=True)]
        finally:
            book.close()
    raise ExportError("Only .xls and .xlsx survey exports are supported")


def cell(rows: Sequence[Sequence[object]], r: int, c: int) -> object:
    return rows[r][c] if r < len(rows) and c < len(rows[r]) else None


def clean_label(label: object) -> str:
    """Strip the legacy instructor-name suffix; never output teacher names."""
    if not isinstance(label, str) or not label.strip():
        raise ExportError("A rating field is missing its question label")
    return re.sub(r"\s*(?:για τον διδάσκοντα/τη διδάσκουσα|for instructor)\s+[^.\n]+\.?",
                  "", label, flags=re.IGNORECASE).strip()


def parse_rating_block(block: Sequence[Sequence[object]], participants: int) -> Optional[float]:
    """Weighted frequency mean; verify distribution and explicit exclusions.

    Recognises five/six-point ratings and missing/not-shown rows in the source
    layout. Does not trust a cached mean when counts are available.
    """
    ratings: dict[int, int] = {}
    missing: dict[str, int] = {}
    for row in block:
        label = normalize_text(row[0]) if row and row[0] is not None else ""
        value = row[1] if len(row) > 1 else None
        match = RATING.fullmatch(label)
        if match:
            rating = int(match.group(1))
            if rating in ratings:
                raise ExportError("Duplicate rating row")
            ratings[rating] = count_value(value)
        elif "no answer" in label or "καμια απαντηση" in label:
            if "no_answer" in missing:
                raise ExportError("Duplicate no-answer row")
            missing["no_answer"] = count_value(value)
        elif "not shown" in label or "μη εμφανιζομενο" in label:
            if "not_shown" in missing:
                raise ExportError("Duplicate not-shown row")
            missing["not_shown"] = count_value(value)
    scale = len(ratings)
    if scale not in (5, 6) or set(ratings) != set(range(1, scale + 1)):
        raise ExportError("Expected a complete contiguous five- or six-point rating scale")
    if set(missing) != {"no_answer", "not_shown"}:
        raise ExportError("Missing no-answer/not-shown rows")
    denominator = participants - sum(missing.values())
    if denominator < 0 or sum(ratings.values()) != denominator:
        raise ExportError("Rating frequencies do not reconcile with participant count")
    if denominator == 0:
        return None
    raw = sum(k * v for k, v in ratings.items()) / denominator
    return normalize_6_to_5(raw) if scale == 6 else raw


def question_signature(section: Sequence[Question]) -> tuple:
    return tuple((q.field, normalize_text(q.label)) for q in section)


def combine_teacher_sections(sections: Sequence[Sequence[Question]]) -> tuple[tuple[Question, ...], str]:
    """Adapt original 26-field and 12-instructor/14-shared combination.

    Full sections with matching question signatures are averaged equally per
    question. Partial sections must match the first 12 of a single common full
    section; the 14 common questions are included once. Ambiguity is rejected.
    """
    if not sections or any(not s for s in sections):
        raise ExportError("No complete instructor question sections")
    full = [tuple(s) for s in sections if len(s) == QUESTION_COUNT]
    if not full:
        raise ExportError("At least one complete 26-question section is required")
    base = full[0]
    if len(full) == len(sections):
        if any(question_signature(s) != question_signature(base) for s in full):
            raise ExportError("Full instructor sections disagree on question signatures")
        out = tuple(Question(q.field, q.label,
                              available_mean([s[i].score for s in full]))
                    for i, q in enumerate(base))
        return out, "full matching instructor sections"
    if len(full) != 1 or any(len(s) != TEACHER_QUESTIONS for s in sections if len(s) != QUESTION_COUNT):
        raise ExportError("Unsupported or ambiguous shared-question layout")
    if any(question_signature(s[:TEACHER_QUESTIONS]) != question_signature(base[:TEACHER_QUESTIONS])
           for s in sections):
        raise ExportError("Instructor-specific question signatures do not match")
    merged = tuple(Question(q.field, q.label,
                            available_mean([s[i].score for s in sections]))
                   for i, q in enumerate(base[:TEACHER_QUESTIONS]))
    return merged + base[TEACHER_QUESTIONS:], "12 instructor-specific + 14 shared questions"


def parse_course_rows(code: str, rows: list[list[object]]) -> Course:
    participants = count_value(cell(rows, 1, 1))
    if participants == 0:
        return Course(code, 0, (), "NO_DATA", "no responses")
    headers: list[tuple[int, int]] = []
    for i, row in enumerate(rows):
        if row and row[0] is not None:
            match = HEADER.match(normalize_text(row[0]))
            if match:
                headers.append((i, int(match.group(1))))
    if not headers or headers[0][1] != 1:
        raise ExportError("Could not recognise survey rating blocks")
    sections: list[list[Question]] = []
    for j, (pos, field) in enumerate(headers):
        if field == 1:
            sections.append([])
        if field in EXCLUDED_FIELDS:
            continue
        if not sections:
            raise ExportError("Missing initial question field")
        if sections[-1] and field <= sections[-1][-1].field:
            raise ExportError("Question fields repeat or are out of sequence")
        limit = headers[j+1][0] if j+1 < len(headers) else len(rows)
        label = clean_label(cell(rows, pos+1, 0))
        score = parse_rating_block(rows[pos+2:limit], participants)
        sections[-1].append(Question(field, label, score))
    for section in sections:
        fields = tuple(q.field for q in section)
        if fields not in (EXPECTED_FIELDS, EXPECTED_FIELDS[:TEACHER_QUESTIONS]):
            raise ExportError("Unsupported question field sequence")
    questions, layout = combine_teacher_sections(sections)
    if not any(q.score is not None for q in questions):
        raise ExportError("Responses exist but no valid rating scores were found")
    return Course(code, participants, questions, "OK", layout)


def course_code(path: Path) -> str:
    match = re.search(r"\(([^()]+)\)", path.stem)
    return match.group(1) if match else path.stem


def identify_semester(name: str) -> Optional[str]:
    value = normalize_text(name)
    if value.startswith(("autumn", "fall", "winter", "χειμερινο")):
        return "Autumn"
    if value.startswith(("spring", "εαρινο")):
        return "Spring"
    return None


def collect_exports(root: Path) -> dict[str, list[Path]]:
    dirs: dict[str, Path] = {}
    for child in sorted(root.iterdir()):
        semester = identify_semester(child.name) if child.is_dir() else None
        if semester:
            if semester in dirs:
                raise ExportError(f"More than one folder for {semester}")
            dirs[semester] = child
    result = {}
    for semester in SEMESTERS:
        if semester not in dirs:
            continue
        files = [p for p in sorted(dirs[semester].rglob("*"))
                 if p.is_file() and p.suffix.lower() in {".xls", ".xlsx"}
                 and not p.name.startswith("~$")
                 and not p.stem.lower().endswith("_processed")]
        if files:
            result[semester] = files
    if not result:
        raise ExportError("No survey exports found in recognised semester folders")
    return result


def load_semesters(root: Path, log=print) -> tuple[Semester, ...]:
    semesters = []
    for name, paths in collect_exports(root).items():
        courses = []
        seen = set()
        for path in paths:
            code = course_code(path)
            if code in seen:
                raise ExportError(f"Duplicate course code in {name}: {code}")
            seen.add(code)
            try:
                course = parse_course_rows(code, read_first_sheet(path))
            except ExportError as exc:
                raise ExportError(f"{path.name}: {exc}") from exc
            courses.append(course)
            log(f"[{course.status}] {name} / {code}")
        semester = Semester(name, tuple(courses))
        _ = semester.question_means  # validate cross-course compatibility
        semesters.append(semester)
    return tuple(semesters)
