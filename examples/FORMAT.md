# Fictional input format

Generate the example rather than downloading actual evaluation exports:

```bash
python -m quality_toolkit demo --workspace demo-run
```

Each example XLSX uses its first worksheet. B2 contains the aggregate number of questionnaires submitted for the course. For each rated field, the first two columns are:

| Column A | Column B |
|---|---:|
| Statistics for field 1 | |
| Clarity of explanation | |
| Rating | Frequency |
| 1 (1) | 0 |
| 2 (2) | 1 |
| 3 (3) | 2 |
| 4 (4) | 3 |
| 5 (5) | 3 |
| No answer | 1 |
| Not shown | 0 |

For this block B2 is 10, and the valid count is 9; the mean is 35 / 9 = 3.8889. A six-point block includes the 6 (6) row. With no valid rating, the score is missing. All labels and frequencies here are fictional.

The supported legacy field sequence is 1–27 excluding field 17, yielding 26 rated questions. Each instructor section starts at field 1. Supported patterns: complete identical 26-question signatures for each instructor; or one full section with additional first-12 sections sharing the remaining 14 questions. The same field and label signature is required across evaluated courses in a semester.

The generator creates two semesters, seven fictional course exports, both rating scales, duplicated complete instructor sets, a shared-tail instructor layout, and one zero-response course.
