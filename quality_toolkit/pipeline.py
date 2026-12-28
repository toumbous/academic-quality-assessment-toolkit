"""Application orchestration and publication-safe output handling."""
from pathlib import Path
from .core import load_semesters
from .reporting import build_workbooks, build_pdf, prepend_intro


def run_pipeline(input_dir: Path, output_dir: Path, *, title: str, year: str,
                 synthetic: bool = False, intro: Path | None = None,
                 allow_ai: bool = False, model: str | None = None, log=print) -> Path:
    input_dir = input_dir.resolve()
    output_dir = output_dir.resolve()
    if not input_dir.is_dir():
        raise ValueError("Select an existing input directory")
    if output_dir == input_dir or input_dir in output_dir.parents:
        raise ValueError("Output must be outside the survey input directory")
    if output_dir.exists() and any(output_dir.iterdir()):
        raise FileExistsError("Use a new or empty output directory to avoid overwriting reports")
    if intro is not None and not intro.is_file():
        raise ValueError("Introduction PDF does not exist")
    semesters = load_semesters(input_dir, log=log)
    commentary = None
    if allow_ai:
        from .ai import generate_commentary
        commentary = generate_commentary(semesters, model=model)
    output_dir.mkdir(parents=True, exist_ok=True)
    build_workbooks(semesters, output_dir)
    report = build_pdf(semesters, output_dir / "assessment_report.pdf", title=title,
                       year=year, synthetic=synthetic, commentary=commentary)
    if intro is not None:
        report = prepend_intro(intro, report, output_dir / "assessment_report_with_intro.pdf")
    log("[SUCCESS] Report and audit workbooks generated")
    return report
