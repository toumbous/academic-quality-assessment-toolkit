# Academic Quality Assessment Toolkit

A local-first Python toolkit for validating aggregate academic course evaluation exports and producing audit-ready spreadsheets, charts and PDF reports.

**Portfolio edition, v0.1.0 — synthetic demonstration.** Developed from the author's earlier university quality-assessment automation. The repository contains a generalised implementation and fictional examples, not institutional questionnaires or reports. It is not an official university system.

[View the synthetic example report](examples/synthetic_assessment_report.pdf)

## Why it exists

Recurring course evaluation reporting involves repetitive manual spreadsheet transformation, scale conversion, aggregation and document preparation. This tool turns a structured folder of exported questionnaires into repeatable outputs. It preserves the original workflow's weighted frequency calculation, five-/six-point normalisation, multi-instructor section handling, zero-response courses, semester summaries and PDF generation. The portfolio edition adds explicit structural validation, a modular layout, synthetic fixtures, local-only defaults and automated tests.

## Quick start

Python 3.10+. Create a virtual environment and install from the repository root:

```bash
python -m venv .venv
# Linux/macOS:
source .venv/bin/activate
# Windows PowerShell, instead: .venv\Scripts\Activate.ps1
python -m pip install .
python -m quality_toolkit demo --workspace demo-run
```

The demo generates fictional aggregate exports, runs the same reporting code used for inputs, then saves:

- `demo-run/output/assessment_report.pdf`
- `demo-run/output/question_means.xlsx`
- `demo-run/output/response_counts.xlsx`

No credentials, internet access or AI calls are needed after installing dependencies.

### Use the toolkit

```bash
python -m quality_toolkit report --input ./input --output ./output --year "2026-27"
python -m quality_toolkit gui
```

The GUI requires Tkinter and a graphical desktop (on some Linux distributions install the OS Python Tk package). The CLI works headlessly. Use a new or empty output directory outside the input directory. An optional `--intro cover.pdf` prepends an authorised cover without editing the original PDF. Unlike the institutional tool, this edition does **not** rewrite or strip template-specific cover pages.

## Input format

This is a specific **aggregate rating-block adapter**, not a generic importer for arbitrary XLS/XLSX layouts. See [the documented format](examples/FORMAT.md) and [fixture generator](quality_toolkit/demo.py).

Expected input folders are `Autumn/` and/or `Spring/`; recognises Fall/Winter and legacy Greek semester names. First sheet: B2 contains the total course response count; each question block has an indexed field header, question label, rating frequencies and explicit no-answer/not-shown rows. XLS and XLSX are read as values. Instructor names in the recognised suffix pattern are removed, but future formats may need extra privacy checks.

## Calculation and validation

- Valid ratings are contiguous on a five- or six-point ordinal scale; frequency counts must reconcile to B2 less the non-response/not-shown counts.
- Six-point means are mapped via `1 + (mean - 1) * 4/5`. Missing ratings are represented by None, never averaged as zero.
- Preserves the original layout convention: 26 rated fields, excluding field 17; one or more matching full instructor sections, or one full section and partial 12-question instructor sections with a shared 14-question tail. Ambiguous layouts and nonmatching question signatures fail explicitly.
- Question means average instructors equally when appropriate. Course means average available questions equally. Semester means average evaluated courses equally (not by enrolment or participants). This is an analytical convention, not a general accreditation standard.
- Counts sum course responses, not unique students or response rates. Zero-response courses stay visible in the counts.
- Generated spreadsheets contain no source-file paths. Source files are never altered; output is written separately. Question and course labels may still be sensitive: review before distributing reports. Inputs and generated real reports must not be added to this repository.

## Optional AI summary (off by default)

```bash
python -m pip install '.[ai]'
# Set OPENAI_API_KEY and OPENAI_MODEL in your environment; never commit them.
python -m quality_toolkit report --input ./input --output ./output --year "2026-27" --ai
```

Use the flag **only if authorised to transmit aggregates**. This implementation deliberately restricts the API payload to semester-level course counts and means; it does not transmit files, teacher names, question text, source paths or course identifiers. Means of fewer than three evaluated courses are suppressed. This is a conservative demonstration safeguard, not a guarantee of anonymisation or regulatory compliance. The output is labelled AI-generated and requires human review. GUI processing never calls an external model. No live API call is needed for tests.

## Architecture

```mermaid
flowchart LR
    A["XLS / XLSX aggregate exports"] --> B["Format adapter + validation"]
    B --> C["Scale normalisation + aggregation"]
    C --> D["Audit workbooks"]
    C --> E["Charts & PDF"]
    C -. "explicit opt-in only" .-> F["Restricted AI summary"]
    F -.-> E
```

- `quality_toolkit/core.py`: input adapter, validation & calculation
- `quality_toolkit/reporting.py`: Excel audit and PDF outputs
- `quality_toolkit/pipeline.py`: orchestration, separate output directory
- `quality_toolkit/ai.py`: optional external aggregate-only commentary
- `quality_toolkit/gui.py`: non-blocking Tkinter interface
- `quality_toolkit/demo.py`: fictional fixtures
- `tests/`: automated regression tests

Run tests locally with `python -m unittest discover -s tests -v`. The CI workflow also generates a synthetic report. The initial local regression run uses synthetic XLSX and a synthetic binary XLS fixture converted from the generator; no claim is made that every historical institutional XLS export is supported. Live AI operation and GUI rendering were not tested as part of the headless demo.

## Author and provenance

Georgios Giannoulis — developed from a real academic quality-reporting workflow (original Python implementation, automated aggregation, visualisation, report generation and optional AI analysis). This portfolio release was adapted with AI-assisted coding and validation. It is distinct from the original production version; the original operational runtime estimates are not benchmark claims for this edition.

No affiliation, endorsement or accreditation claim is made. For use with real institutional data, obtain appropriate permission, validate the question layout and calculation rules, and review all outputs. This public portfolio is provided for inspection; no open-source licence has been selected.
