# Survey Export Format Reference

## Sprig (in-product surveys)
- **Header structure:** Row 1 = column metadata labels, Row 2 = full question text. Skip both with `skiprows=[1,2]`.
- **Skip marker:** Questions not shown to a user appear as `[skipped by user]` — treat as NaN.
- **Multi-line question text:** Some question text contains newlines mid-cell (Q3 in custom_agent_usage_30days.csv). `skiprows=[1,2]` handles this automatically.
- **Attributes:** Columns like `Attribute_1`, `Attribute_2`, `Attribute_3` map to `COUNTRY`, `IS_SPACE_ADMIN`, `USER_ID` (check row 2 before skipping).
- **Event properties:** `eventProperties` column is JSON — parse with `json.loads()` if needed (e.g. `count` field for thread depth).

## Qualtrics
- Row 1 = full question text, Row 2 = `{"ImportId":"QID1_TEXT"}` JSON. Skip with `skiprows=[1,2]`.
- `StartDate`, `EndDate`, `ResponseId`, `RecipientEmail` — drop all PII cols before export.
- Scale values are text labels ("Strongly agree") — map using `AGREE_SCALE` or `SAT_SCALE` dicts.

## Typeform
- Single header row, no skip needed.
- Open-text columns named after the full question text — truncate to 40 chars for display.
- `submitdate` column for timing analysis.

## Google Forms
- Single header row. Column names = full question text (often very long).
- `Timestamp` column in format `MM/DD/YYYY HH:MM:SS`.
- No skip needed, but rename columns before analysis.

## SurveyMonkey
- Two-row header: Row 1 = question group, Row 2 = sub-question. Combine with `df.columns = [f"{a} — {b}".strip(" —") for a,b in zip(row1, row2)]`.
- Respondent ID column: `Respondent ID`.
- Skip rows 1–2, reconstruct column names manually.

## Common Pitfalls
- **Mixed numeric/text in rating cols:** Some exports mix "5" and "Very satisfied" in the same column — coerce with `pd.to_numeric(col, errors='coerce')` then fall back to text map.
- **Time columns with timezone:** Normalize to UTC before any date math.
- **BOM in CSV:** Open with `encoding='utf-8-sig'` if you see `\ufeff` at start.
- **Chinese/Japanese characters in free-text:** Ensure `ensure_ascii=False` when writing JSON stats.
