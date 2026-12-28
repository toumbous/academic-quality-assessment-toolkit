"""Excel audit workbooks and local PDF reporting, adapted from the MODIP workflow."""
from __future__ import annotations

import io
from pathlib import Path
from xml.sax.saxutils import escape

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .core import Semester

INK = "#14363E"
ACCENT = "#236C68"
LIGHT = "#E8F2F1"


def fmt(value: float | None) -> str:
    return "N/A" if value is None else f"{value:.2f}"


def safe_cell(value):
    """Prevent user-provided labels becoming spreadsheet formulas."""
    return "'" + value if isinstance(value, str) and value.startswith(("=", "+", "-", "@")) else value


def style_sheet(ws, widths):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=INK[1:])
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "B2"
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def build_workbooks(semesters: tuple[Semester, ...], output: Path) -> tuple[Path, Path]:
    averages, counts = Workbook(), Workbook()
    averages.remove(averages.active)
    counts.remove(counts.active)
    for semester in semesters:
        a = averages.create_sheet(semester.name)
        c = counts.create_sheet(semester.name)
        a.append(["Question / metric", *[safe_cell(course.code) for course in semester.courses], "Course-weighted mean"])
        c.append(["Course", "Responses", "Status", "Layout"])
        for course in semester.courses:
            c.append([safe_cell(course.code), course.participants, course.status, course.layout])
        for i, q in enumerate(semester.question_means):
            a.append([safe_cell(q.label), *[course.questions[i].score if course.questions else None
                                       for course in semester.courses], q.score])
        a.append(["Overall mean", *[course.score for course in semester.courses], semester.score])
        for row in a.iter_rows(min_row=2, min_col=2):
            for cell in row:
                cell.number_format = "0.00"
        style_sheet(a, [62, *([17] * len(semester.courses)), 24])
        style_sheet(c, [24, 15, 16, 48])
    # Never place generated files beside original input workbooks.
    means_path, counts_path = output / "question_means.xlsx", output / "response_counts.xlsx"
    averages.save(means_path)
    counts.save(counts_path)
    return means_path, counts_path


def chart(semester: Semester) -> io.BytesIO:
    """Per-course means on the common scale, missing scores remain absent."""
    courses = [c for c in semester.courses if c.score is not None]
    fig, ax = plt.subplots(figsize=(7.1, 2.5), layout="constrained")
    if courses:
        ax.bar([c.code for c in courses], [c.score for c in courses], color=ACCENT, width=.57)
        ax.set_ylim(0, 5)
        ax.set_ylabel("Mean rating (1–5)")
        ax.tick_params(axis="x", labelrotation=25)
        ax.spines[["top", "right"]].set_visible(False)
        ax.grid(axis="y", alpha=.2)
        ax.set_axisbelow(True)
    else:
        ax.text(.5, .5, "No evaluated courses", ha="center", va="center")
        ax.set_axis_off()
    buffer = io.BytesIO()
    fig.savefig(buffer, format="png", dpi=180, facecolor="white")
    plt.close(fig)
    buffer.seek(0)
    return buffer


def build_pdf(semesters: tuple[Semester, ...], path: Path, *, title: str, year: str,
              synthetic: bool = False, commentary: str | None = None) -> Path:
    font_dir = Path(matplotlib.get_data_path()) / "fonts" / "ttf"
    pdfmetrics.registerFont(TTFont("ReportSans", str(font_dir / "DejaVuSans.ttf")))
    pdfmetrics.registerFont(TTFont("ReportSansBold", str(font_dir / "DejaVuSans-Bold.ttf")))
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="ReportTitle", fontName="ReportSansBold", fontSize=28, leading=32,
                              textColor=colors.HexColor(INK), spaceAfter=12))
    styles.add(ParagraphStyle(name="ReportH", fontName="ReportSansBold", fontSize=16, leading=19,
                              textColor=colors.HexColor(INK), spaceBefore=10, spaceAfter=6))
    styles.add(ParagraphStyle(name="ReportBody", fontName="ReportSans", fontSize=10.4, leading=15,
                              textColor=colors.HexColor("#22353E"), spaceAfter=7))
    styles.add(ParagraphStyle(name="Note", parent=styles["ReportBody"], fontSize=9, leading=12,
                              textColor=colors.HexColor("#475B65")))
    styles.add(ParagraphStyle(name="Cell", parent=styles["ReportBody"], fontSize=9, leading=12, spaceAfter=0))
    def p(value, style="ReportBody"):
        return Paragraph(escape(str(value)), styles[style])
    def table(rows, widths, headers=True):
        entries = [[Paragraph(escape(str(x)), styles["Cell"]) for x in row] for row in rows]
        t = Table(entries, colWidths=widths, repeatRows=1 if headers else 0, hAlign="LEFT")
        rules = [("VALIGN", (0,0), (-1,-1), "TOP"), ("TOPPADDING", (0,0), (-1,-1), 6),
                 ("BOTTOMPADDING", (0,0), (-1,-1), 6), ("LEFTPADDING", (0,0), (-1,-1), 7),
                 ("RIGHTPADDING", (0,0), (-1,-1), 7), ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor(LIGHT)]),
                 ("LINEBELOW", (0,0), (-1,0), 1, colors.HexColor(ACCENT))]
        t.setStyle(TableStyle(rules))
        return t
    margin = 19*mm
    width = A4[0] - 2*margin
    doc = SimpleDocTemplate(str(path), pagesize=A4, rightMargin=margin, leftMargin=margin,
                            topMargin=22*mm, bottomMargin=20*mm, title=title)
    story = [p("ACADEMIC QUALITY ASSESSMENT", "Note"), p(title, "ReportTitle"), p(year, "ReportH")]
    if synthetic:
        story.append(p("SYNTHETIC DEMONSTRATION — all course codes, questionnaire labels and frequencies are fictional.", "Note"))
    story.extend([p("Summary", "ReportH"),
                  p("Course evaluation exports are validated locally, converted to a common 1–5 scale, and aggregated across available responses. No-response courses are retained in the counts but excluded from means."),
                  table([["Semester", "Courses", "Evaluated", "Responses*", "Mean"]]+
                        [[s.name, len(s.courses), s.evaluated_courses, s.responses, fmt(s.score)] for s in semesters],
                        [width*.27, width*.17, width*.18, width*.20, width*.18]),
                  Spacer(1, 10), p("*Sum of questionnaire counts across courses; not unique students.", "Note"),
                  p("Interpretation and limitations", "ReportH"),
                  p("Course and instructor means are equally weighted, not weighted by enrolment or individual respondent count. Missing or not-shown ratings do not contribute. A six-point scale is linearly mapped to the common five-point scale. Available evaluations may not represent the programme as a whole; response counts are not response rates."),
                  p("The toolkit checks input structure and frequency reconciliation. The output requires review by an authorised analyst; it is not an accreditation determination.", "Note")])
    for s in semesters:
        story.extend([PageBreak(), p(s.name + " semester", "ReportTitle"), p(f"{len(s.courses)} course exports · {s.evaluated_courses} evaluated · {s.responses} course responses*"),
                      p("Course-level results", "ReportH"),
                      table([["Course", "Responses", "Mean", "Status"]]+[[c.code,c.participants,fmt(c.score),c.status] for c in s.courses],
                            [width*.35,width*.23,width*.20,width*.22]),
                      Spacer(1, 12), Image(chart(s), width=width, height=width*2.5/7.1),
                      p("Question-level means", "ReportH")])
        qs = [q for q in s.question_means if q.score is not None]
        if qs:
            ranked = sorted(qs, key=lambda q:q.score, reverse=True)
            selected = ranked[:3] + ([q for q in ranked[-3:] if q not in ranked[:3]])
            story.append(table([["Question (selected highest and lowest)", "Mean"]]+[[q.label,fmt(q.score)] for q in selected],
                               [width*.81,width*.19]))
        else:
            story.append(p("No recorded ratings."))
    if commentary:
        story.extend([PageBreak(), p("Optional AI-generated commentary", "ReportTitle"),
                      p("Draft for human review; generated from restricted aggregate statistics, not independent evidence.", "Note"),
                      *[p(line) for line in commentary.splitlines() if line.strip()]])
    def footer(canvas, _doc):
        canvas.setStrokeColor(colors.HexColor(LIGHT)); canvas.line(margin, 13*mm, A4[0]-margin, 13*mm)
        canvas.setFont("Helvetica", 8); canvas.setFillColor(colors.HexColor("#475B65"))
        canvas.drawString(margin, 9*mm, "Academic Quality Assessment Toolkit" + (" | Synthetic data" if synthetic else ""))
        canvas.drawRightString(A4[0]-margin, 9*mm, str(canvas.getPageNumber()))
    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return path


def prepend_intro(intro: Path, report: Path, destination: Path) -> Path:
    """Prepend a user-selected PDF without modifying either source."""
    writer = PdfWriter()
    for path in (intro, report):
        for page in PdfReader(path).pages:
            writer.add_page(page)
    with destination.open("wb") as stream:
        writer.write(stream)
    writer.close()
    return destination
