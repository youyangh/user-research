---
name: survey-to-notion
description: >
  Survey analysis skill: reads a CSV survey export, performs statistical and thematic
  analysis in Python, then writes a formatted research report directly to a specified
  Notion database.

  Use this skill when the user wants to analyze a survey and publish findings to Notion.
  Triggers on phrases like "analyze this survey and add to Notion", "run a survey
  analysis and post it", "CSAT analysis to Notion", or any combination of
  survey/research analysis + a Notion destination.
---

# Survey → Notion Skill

Turn a raw survey CSV into a formatted Notion research report.

---

## When You're Invoked

The user provides a survey data file (CSV or Excel) and a Notion database to post to.

Confirm with the user if unclear:
- Which Notion database to post to (e.g. "Youyang Docs")
- Which columns are the key questions (if column names are opaque)
- Any specific segments or cross-tabs they want

---

## Step 1 — Inspect the Data

Read the first 5 rows to understand structure before writing any code.

```python
import pandas as pd
df_raw = pd.read_csv('file.csv', nrows=5)
print(df_raw.shape, df_raw.columns.tolist())
```

**Sprig export detection** — if row 1 contains column descriptions and row 2 is a
second header row, skip both:
```python
df = pd.read_csv('file.csv', skiprows=[1, 2], header=0)
```

**Identify column types:**
- **CSAT / rating cols** — numeric 1–5 scale, names like `Q1_Response`, `_Sat`, `rating`, `score`
- **Multi-select cols** — fixed option values repeating across rows (e.g. agent type, feature name)
- **Free-text "Other" cols** — open-ended additions to a multi-select (e.g. `Q2_Response_Other`)
- **Numeric estimate cols** — time savings, counts, dollar amounts (e.g. `Q3_Response`)
- **Open-text experience cols** — free-form qualitative feedback (e.g. `Q4_Response`)
- **Attribute cols** — segmentation fields like country, `IS_SPACE_ADMIN`, role, plan tier

If column names are ambiguous, ask the user one question: "I see columns X, Y, Z —
which are your main satisfaction metrics and which are open-text feedback?"

---

## Step 2 — Run the Analysis (Python)

Write and run a Python script to compute all stats needed for the Notion report.
Use `scripts/build_excel.py` as a reference for analysis patterns (ignore the Excel
output parts — just use the analysis logic).

Key analysis blocks to implement:

### 2a. CSAT Distribution (for any 1–5 numeric rating column)
- Count and % per score level (1–5)
- Mean score, Top-2 Box % (scores 4–5), Bottom-2 Box % (scores 1–2)

### 2b. Multi-Select Frequency (for categorical choice columns)
- Count and % per option (of respondents who answered, and of all responses)
- Sort descending by count

### 2c. Thematic Analysis — Free-text "Other" (short open-ended)
- Build a keyword → theme map tailored to the domain
- Classify each response into 1+ themes (allow multi-theme)
- Collect 2–3 example responses per theme
- See `references/thematic_analysis.md` for reusable keyword patterns

### 2d. Numeric Estimate Analysis (e.g. time savings)
- Parse values with regex to handle mixed formats: "30", "30 min", "2 hours", "2-3h"
- Convert all to a common unit (minutes recommended)
- **Before computing stats, audit and exclude bad rows.** Common issues to check:
  - Non-numeric strings that regex partially matched (e.g. email addresses, URLs)
  - Implausibly large values (e.g. "40 hours/week" from a single agent — likely a typo or cumulative)
  - Cumulative/lifetime estimates stated as weekly (e.g. "more than 1200 min" — read the raw text)
  - One-time task descriptions framed as weekly savings (e.g. "I have 800 products to process")
  - Use IQR upper fence (Q3 + 1.5×IQR) to flag statistical outliers; inspect each flagged row's raw text before deciding to exclude
  - Document every exclusion with the raw value and reason; add to the Methodology section of the report
- Bucket into distribution ranges: 0, <30m, 30–60m, 1–3h, 3–5h, 5h+
- Compute median, mean, % zero, % ≥1h on the **cleaned** dataset
- Report both cleaned median and mean; note if mean >> median (indicates remaining high-value tail skew)
- Separately classify non-numeric qualitative responses into themes

### 2e. Thematic Analysis — Long open-text experience (e.g. Q4)
- Build a domain-specific keyword → theme map (positive, reliability, ease of use,
  feature requests, permissions, cost, performance)
- Count theme frequency; flag responses ≥30 chars as "substantive"
- Select 1–2 representative quotes per theme (prefer responses with specific detail)

### 2f. CSAT × Use Case Cross-Tab (Q1 × Q2)
Always run this when the survey has both a CSAT column and a categorical use-case/segment column.
- For each named category (e.g. agent type), compute: n, mean, Top-2 Box %, Bottom-2 Box %, score distribution (1–5)
- Sort rows by mean CSAT descending
- Flag any segment whose Bottom-2 Box % is ≥ 1.5× the overall rate — that's a reliability/friction signal worth calling out
- Include an "All respondents" row for reference

### 2g. Numeric Estimate × Use Case Cross-Tab (Q3 × Q2)
Always run this when the survey has both a numeric estimate column and a categorical use-case/segment column.
- For each named category, compute: n (numeric responses), median, mean, % ≥ 1 hr, bucket distribution
- Note the Q3 numeric response rate per segment — low response rates make medians directional only; flag this in the Notion report
- Look for surprising inversions (e.g. low-satisfaction segment with high time savings) — these are usually the most actionable insights

Print all results to stdout — you'll use these numbers directly when writing the
Notion report in Step 3.

---

## Step 3 — Post Report to Notion

### 3a. Find the target database

Use `mcp__notion-dev2__notion-search` with `content_search_mode: workspace_search`
to find the database by name. Then `mcp__notion-dev2__notion-fetch` its ID to get
the schema and data source ID (`collection://...`).

### 3b. Map properties

Common Youyang Docs schema fields:
- `Name` — page title (string)
- `Tags` — JSON array from: `["AI","Research","Report","UXR","Agent","Plan","Knowledge","Deep Research"]`
- `Status` — one of `"Not started"`, `"In progress"`, `"Done"`, `"Archive"`
- `Team/Dept` — free text
- `date:Date:start` — ISO date string (e.g. `"2026-04-01"`)

### 3c. Write the Notion report

Use `mcp__notion-dev2__notion-create-pages` with `parent.type = "data_source_id"`.

**Report structure** (Notion-flavored Markdown):

```
## Overview
[1-paragraph context: what survey, n=, when, purpose]

---

## Q1 — [Question text]
[Markdown table: score, label, count, %]
**Key metrics:** mean, top-2 box %, bottom-2 box %
**Takeaway:** [1-2 sentence interpretation]

---

## Q2 — [Question text]
[Markdown table: option, count, % answered, % all]
**Takeaway:** [interpretation]

---

## Q2 "Other" — Thematic Analysis
[Markdown table: theme, count, %]
**Example responses by theme:** [bulleted quotes per theme]
**Takeaway:** [interpretation]

---

## Q3 — [Question text]
[Distribution table + summary stats table]
[Qualitative themes table]
**Takeaway:** [interpretation]

---

## Q4 — [Question text]
[Theme frequency table]
### Representative Quotes
[Grouped blockquotes by theme with bold theme headers]
**Takeaway:** [interpretation]

---

## Q1 × Q2 — CSAT by [Use Case / Segment]
[Table: segment | n | mean | top-2 box % | bot-2 box % | score dist 1–5]
Sorted by mean descending. Include "All respondents" row.
**Takeaway:** [call out highest/lowest satisfaction segments and what drives the gap]

---

## Q2 × Q3 — [Numeric Estimate] by [Use Case / Segment]
[Table: segment | n numeric | median | mean | ≥1hr % | bucket distribution]
Note response rate caveat if n is small per segment.
**Takeaway:** [highlight surprising inversions or standout segments]

---

## Recommendations
[Priority table: P0/P1/P2 | Area | Action]

---

## Methodology
[Table: field, detail — survey tool, trigger, collection period, n, scale, parsing notes]
```

### 3d. Report back

```
✅ Notion report: [page title] → [URL]
```

---

## Handling Common Survey Formats

See `references/survey_formats.md` for Sprig, Qualtrics, Typeform, Google Forms,
SurveyMonkey export quirks (header rows, encoding, skip logic markers).

---

## What Good Output Looks Like

**Notion page:** Tagged correctly, shows up in the right database view, structured so
stakeholders can read top-to-bottom and absorb findings + recommendations without
needing any additional files.
