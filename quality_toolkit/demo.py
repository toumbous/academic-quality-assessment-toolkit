"""Generate fictional aggregate survey exports (no source workbooks used)."""
from pathlib import Path
from openpyxl import Workbook

# Synthetic, illustrative question labels, not copied from institutional exports.
LABELS = (
    "Clarity of explanation", "Organisation of teaching", "Useful examples",
    "Feedback quality", "Appropriate pace", "Learning support",
    "Encouragement of questions", "Preparedness of instructor",
    "Accessibility of materials", "Clarity of expectations", "Teaching engagement",
    "Assessment guidance", "Course structure", "Learning resources",
    "Workload balance", "Relevance of activities", "Learning objectives",
    "Opportunity for practice", "Assessment alignment", "Time for reflection",
    "Course communication", "Inclusiveness of environment", "Independent study support",
    "Practical application", "Overall learning experience", "Overall satisfaction",
)
FIELDS = tuple(i for i in range(1, 28) if i != 17)


def make_rows(participants: int, *, scale: int = 5, seed: int = 0,
              shared: bool = False, full_duplicate: bool = False):
    rows = [["Synthetic course evaluation export", None], ["Responses", participants], [None, None]]
    if participants == 0:
        return rows
    sections = [26, 12] if shared else ([26, 26] if full_duplicate else [26])
    for section, n_questions in enumerate(sections):
        for i in range(n_questions):
            field = FIELDS[i]
            rows.append([f"Statistics for field {field}", None])
            rows.append([LABELS[i], None])
            rows.append(["Rating", "Frequency"])
            no_answer = int((i + seed) % 7 == 0)
            not_shown = int((i + seed) % 11 == 0)
            answered = participants - no_answer - not_shown
            # Deliberately varied, non-random and reproducible response distributions.
            frequencies = [0] * scale
            for j in range(answered):
                rating = min(scale, max(1, scale - ((j + i + seed + section) % 4)))
                frequencies[rating - 1] += 1
            rows.extend([[f"{k} ({k})", count] for k, count in enumerate(frequencies, 1)])
            rows += [["No answer", no_answer], ["Not shown", not_shown], [None, None]]
    return rows


def write_fixture(path: Path, participants: int, **kwargs):
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    for row in make_rows(participants, **kwargs):
        ws.append(row)
    wb.save(path)


def create_demo(root: Path) -> Path:
    """Write a reproducible two-semester dataset to a new directory."""
    if root.exists() and any(root.iterdir()):
        raise FileExistsError("Demo destination must be empty")
    for semester, series in (
        ("Autumn", [("DEMO101", 16, 5, False, False), ("DEMO102", 11, 6, True, False),
                    ("DEMO103", 9, 5, False, True), ("DEMO104", 0, 5, False, False)]),
        ("Spring", [("DEMO201", 19, 6, False, False), ("DEMO202", 13, 5, True, False),
                    ("DEMO203", 8, 5, False, False)]),
    ):
        for index, (code, count, scale, shared, duplicate) in enumerate(series):
            write_fixture(root / semester / f"Sample course ({code}).xlsx", count,
                          scale=scale, seed=index+1, shared=shared, full_duplicate=duplicate)
    return root
