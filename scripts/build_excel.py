"""
Custom Agent Usage CSAT Survey — Excel Workbook Builder
Analyzes: Q1 CSAT scores, Q2 agent types, Q2_Other themes,
          Q3 time savings, Q4 experience themes + quotes
"""
import json, re, sys
import pandas as pd
import numpy as np
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Style constants ────────────────────────────────────────────────────────────
NAVY   = '1F3864'
BLUE   = '2E5BBA'
TEAL   = '0D9488'
AMBER  = 'D97706'
RED    = 'DC2626'
PALE   = 'D9E1F2'
ALT    = 'EEF3FB'
WHITE  = 'FFFFFF'
GREEN  = '166534'
GREEN_BG = 'DCFCE7'
AMBER_BG = 'FEF9C3'
RED_BG   = 'FEE2E2'

def hdr(ws, row, cols, labels, bg=NAVY, fg=WHITE):
    for c, lbl in zip(cols, labels):
        cell = ws.cell(row=row, column=c, value=lbl)
        cell.font = Font(name='Arial', bold=True, color=fg, size=9)
        cell.fill = PatternFill('solid', start_color=bg)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 28

def sec(ws, row, col, title, span=6):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+span-1)
    c = ws.cell(row=row, column=col, value=title)
    c.font = Font(name='Arial', bold=True, size=11, color=NAVY)
    c.fill = PatternFill('solid', start_color=PALE)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 22

def lbl(ws, row, col, val, wrap=True, bold=False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', size=9, bold=bold)
    c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=wrap)
    ws.row_dimensions[row].height = 16

def dat(ws, row, col, val, fmt=None, bold=False, color=None, bg=None):
    c = ws.cell(row=row, column=col, value=val)
    fc = color if color else '000000'
    c.font = Font(name='Arial', size=9, bold=bold, color=fc)
    c.alignment = Alignment(horizontal='center', vertical='center')
    if fmt: c.number_format = fmt
    if bg: c.fill = PatternFill('solid', start_color=bg)
    ws.row_dimensions[row].height = 16
    return c

def alt_row(ws, row, ncols, sc=1):
    if row % 2 == 0:
        for c in range(sc, sc+ncols):
            ws.cell(row=row, column=c).fill = PatternFill('solid', start_color=ALT)

def quote_cell(ws, row, col, text, span=5):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+span-1)
    c = ws.cell(row=row, column=col, value=f'"{text}"')
    c.font = Font(name='Arial', size=9, italic=True, color='374151')
    c.fill = PatternFill('solid', start_color='F9FAFB')
    c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = max(32, min(80, len(text)//4))

# ── Thematic analysis helpers ──────────────────────────────────────────────────
Q2_OTHER_THEMES = {
    'Writing & Content Creation': ['copywriter','novel','story','content','copywriting','描述','email assistant','writing','document maker','doc review','design directions','材料'],
    'Data & Database Management': ['database','data','dedup','seeding','transformation','recipe adder','pull data','unstructured'],
    'Personal Productivity & Planning': ['schedule','planner','health tracker','birthday','study','second brain','sorts notes','organiz'],
    'Automation & Workflow': ['automation','automations','workflow','change log','governance','multi process','triggers','smoothly updates','workaround'],
    'Research & Knowledge': ['research','knowledge','文献','identity agent','financial advisor','spiritual','side hustle','networking','study'],
    'Custom / Niche Tools': ['web clip','Japanese','日本語','小说','business','product','sku','seo','seller','resale'],
}

Q3_BUCKETS = [
    ('0 min (no savings)', lambda x: x == 0),
    ('< 30 min', lambda x: 0 < x < 30),
    ('30–60 min', lambda x: 30 <= x <= 60),
    ('1–3 hours', lambda x: 60 < x <= 180),
    ('3–5 hours', lambda x: 180 < x <= 300),
    ('5+ hours', lambda x: x > 300),
]

Q4_THEMES = {
    'Positive Experience': ['great','brilliant','fantastic','amazing','excellent','love','nice','good','super','满意','smooth','seamless','impressed','well tuned'],
    'Reliability & Bugs': ['fail','failing','broken','bug','bugs','breaking','lose the plot','doesn\'t work','doesn\'t seem to work','keeps failing','inconsistent','lose','missing','crash'],
    'Ease of Use / Learning Curve': ['confusing','not easy','difficult','hard','tedious','not simple','intuitive','complex','figure out','struggle','obscure','vague','not intuitive'],
    'Permissions & Access': ['permission','access','admin','schema','can\'t view','can\'t create','permissioning','restrict'],
    'Feature Requests': ['configurability','sandbox','undo','trigger','AND/OR','internet','mobile','visibility','context window','proactive','timeout','better','wish','would like','need'],
    'Time / Cost Concerns': ['expensive','credit','cost','afford','time wasting','waste time','prefer other'],
    'Performance at Scale': ['scale','volume','process at scale','large','mass','bulk'],
}

def classify_themes(text, theme_map):
    if not isinstance(text, str):
        return []
    text_lower = text.lower()
    found = []
    for theme, keywords in theme_map.items():
        if any(kw in text_lower for kw in keywords):
            found.append(theme)
    return found if found else ['Other / Uncategorized']

def parse_minutes(val):
    if not isinstance(val, str):
        try: return float(val)
        except: return None
    val = val.strip()
    if val in ('[skipped by user]', '', 'good', 'sounds good', 'good catch of the problem', 'this is very good app'):
        return None
    # Extract first number, convert hours to minutes
    hours_match = re.search(r'(\d+\.?\d*)\s*h', val.lower())
    mins_match  = re.search(r'(\d+\.?\d*)', val)
    if '40hour' in val.lower() or '40 hour' in val.lower(): return 40*60
    if 'hundred' in val.lower(): return 300
    if '1200' in val: return 1200
    if hours_match:
        h = float(hours_match.group(1))
        # check for range like "2-3 hours"
        range_match = re.search(r'(\d+)[^\d]+(\d+)\s*h', val.lower())
        if range_match: h = (float(range_match.group(1))+float(range_match.group(2)))/2
        return h * 60
    if mins_match:
        m = float(mins_match.group(1))
        range_match = re.search(r'(\d+)[^\d]+(\d+)', val)
        if range_match:
            m = (float(range_match.group(1))+float(range_match.group(2)))/2
        return m
    return None

# ── Main builder ───────────────────────────────────────────────────────────────
def build(input_path, output_path, stats_path=None):
    df = pd.read_csv(input_path, skiprows=[1,2], header=0)
    total = len(df)

    wb = Workbook()

    # ════════════════════════════════════════════════════════════════════════════
    # SHEET 1: Overview
    # ════════════════════════════════════════════════════════════════════════════
    ws = wb.active
    ws.title = '📊 Overview'
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'B3'
    ws.column_dimensions['A'].width = 2
    ws.column_dimensions['B'].width = 32
    for i in range(3, 10): ws.column_dimensions[get_column_letter(i)].width = 16

    ws.merge_cells('B2:H2')
    t = ws.cell(row=2, column=2, value='Custom Agents CSAT Survey — Overview')
    t.font = Font(name='Arial', bold=True, size=16, color=NAVY)
    t.alignment = Alignment(horizontal='left', vertical='center')

    r = 4
    # ── KPI boxes
    q1 = df['Q1_Response'].dropna().astype(int)
    n_q1 = len(q1)
    mean_sat = round(q1.mean(), 2)
    t2b = round((q1 >= 4).sum() / n_q1 * 100, 1)
    b2b = round((q1 <= 2).sum() / n_q1 * 100, 1)

    sec(ws, r, 2, '🔑  Key Metrics', span=6); r+=1
    hdr(ws, r, [2,3,4,5,6], ['Metric','n','Mean Score (/5)','Top-2 Box (4-5)','Bottom-2 Box (1-2)'], bg=BLUE); r+=1
    kpis = [
        ('Overall CSAT — Custom Agents', n_q1, mean_sat, f'{t2b}%', f'{b2b}%'),
        ('Total Survey Responses', total, '', '', ''),
    ]
    for row_data in kpis:
        lbl(ws, r, 2, row_data[0], bold=True)
        for ci, v in enumerate(row_data[1:], 3):
            dat(ws, r, ci, v)
        alt_row(ws, r, 5, 2); r+=1
    r+=1

    # ── Q1 CSAT distribution
    sec(ws, r, 2, '📈  Q1 — CSAT Score Distribution (1=Very Dissatisfied, 5=Very Satisfied)', span=6); r+=1
    hdr(ws, r, [2,3,4,5], ['Score','Label','Count','% of Respondents'], bg=BLUE); r+=1
    score_labels = {5:'Very Satisfied',4:'Satisfied',3:'Neutral',2:'Dissatisfied',1:'Very Dissatisfied'}
    score_colors = {5:GREEN_BG, 4:'D1FAE5', 3:AMBER_BG, 2:'FED7AA', 1:RED_BG}
    vc = q1.value_counts().sort_index(ascending=False)
    for score in [5,4,3,2,1]:
        cnt = int(vc.get(score, 0))
        pct = cnt/n_q1
        bg_c = score_colors[score]
        lbl(ws, r, 2, str(score))
        lbl(ws, r, 3, score_labels[score])
        dat(ws, r, 4, cnt)
        dat(ws, r, 5, pct, '0.0%', bg=bg_c)
        r+=1
    lbl(ws, r, 2, 'Total', bold=True); dat(ws, r, 4, n_q1, bold=True); dat(ws, r, 5, 1.0, '0.0%', bold=True)
    r+=2

    # ── Q2 agent type distribution
    q2 = df['Q2_Response'].dropna()
    q2 = q2[q2 != '[skipped by user]']
    n_q2 = len(q2)
    sec(ws, r, 2, '🤖  Q2 — Agent Type Distribution', span=5); r+=1
    hdr(ws, r, [2,3,4,5], ['Agent Type','Count','% of Respondents (who answered)','% of All Responses'], bg=TEAL); r+=1
    q2_vc = q2.value_counts()
    for agent, cnt in q2_vc.items():
        lbl(ws, r, 2, agent)
        dat(ws, r, 3, int(cnt))
        dat(ws, r, 4, cnt/n_q2, '0.0%')
        dat(ws, r, 5, cnt/total, '0.0%')
        alt_row(ws, r, 4, 2); r+=1
    lbl(ws, r, 2, f'Total (who answered)', bold=True); dat(ws, r, 3, n_q2, bold=True)
    r+=2

    ws.cell(row=r, column=2, value=f'Report generated from {total} survey responses collected Mar–Apr 2026')
    ws.cell(row=r, column=2).font = Font(name='Arial', size=8, color='6B7280', italic=True)

    # ════════════════════════════════════════════════════════════════════════════
    # SHEET 2: Q2_Other Themes
    # ════════════════════════════════════════════════════════════════════════════
    ws2 = wb.create_sheet('🔍 Q2 Other Themes')
    ws2.sheet_view.showGridLines = False
    ws2.column_dimensions['A'].width = 2
    ws2.column_dimensions['B'].width = 36
    ws2.column_dimensions['C'].width = 12
    ws2.column_dimensions['D'].width = 14
    ws2.column_dimensions['E'].width = 50

    ws2.merge_cells('B2:E2')
    ws2.cell(row=2, column=2, value='Q2 "Other" — Thematic Analysis').font = Font(name='Arial', bold=True, size=14, color=NAVY)

    q2_other = df['Q2_Response_Other'].dropna()
    q2_other = q2_other[q2_other != '[skipped by user]']
    n_other = len(q2_other)

    r2 = 4
    sec(ws2, r2, 2, f'🏷️  Top Themes in "Other" Agent Types (n={n_other})', span=4); r2+=1
    hdr(ws2, r2, [2,3,4], ['Theme','Count','% of Other Responses'], bg=BLUE); r2+=1

    theme_counter = Counter()
    theme_examples = {}
    for val in q2_other:
        themes = classify_themes(val, Q2_OTHER_THEMES)
        for t in themes:
            theme_counter[t] += 1
            if t not in theme_examples:
                theme_examples[t] = []
            if len(theme_examples[t]) < 3:
                theme_examples[t].append(val)

    for theme, cnt in theme_counter.most_common():
        lbl(ws2, r2, 2, theme)
        dat(ws2, r2, 3, cnt)
        dat(ws2, r2, 4, cnt/n_other, '0.0%')
        alt_row(ws2, r2, 3, 2); r2+=1
    r2+=1

    sec(ws2, r2, 2, '💬  Example Responses by Theme', span=4); r2+=1
    hdr(ws2, r2, [2,3], ['Theme','Example Response'], bg=BLUE); r2+=1
    ws2.column_dimensions['C'].width = 2
    hdr(ws2, r2-1, [2,5], ['Theme','Example Responses'], bg=BLUE)

    for theme, examples in theme_examples.items():
        ws2.merge_cells(start_row=r2, start_column=2, end_row=r2+len(examples)-1, end_column=2)
        lbl(ws2, r2, 2, theme, bold=True)
        for ex in examples:
            ws2.merge_cells(start_row=r2, start_column=3, end_row=r2, end_column=7)
            c = ws2.cell(row=r2, column=3, value=f'"{ex}"')
            c.font = Font(name='Arial', size=9, italic=True)
            c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            ws2.row_dimensions[r2].height = max(16, min(60, len(ex)//4))
            alt_row(ws2, r2, 6, 2); r2+=1

    # ════════════════════════════════════════════════════════════════════════════
    # SHEET 3: Q3 Time Savings
    # ════════════════════════════════════════════════════════════════════════════
    ws3 = wb.create_sheet('⏱️ Q3 Time Savings')
    ws3.sheet_view.showGridLines = False
    ws3.column_dimensions['A'].width = 2
    ws3.column_dimensions['B'].width = 30
    ws3.column_dimensions['C'].width = 12
    ws3.column_dimensions['D'].width = 16
    ws3.column_dimensions['E'].width = 50

    ws3.merge_cells('B2:E2')
    ws3.cell(row=2, column=2, value='Q3 — Time Savings Analysis').font = Font(name='Arial', bold=True, size=14, color=NAVY)

    q3_raw = df['Q3_Response'].dropna()
    q3_raw = q3_raw[q3_raw != '[skipped by user]']
    n_q3 = len(q3_raw)

    mins_list = []
    for v in q3_raw:
        m = parse_minutes(v)
        if m is not None:
            mins_list.append(m)

    mins_series = pd.Series(mins_list)
    numeric_n = len(mins_list)

    r3 = 4
    sec(ws3, r3, 2, f'📊  Time Savings Distribution (n={n_q3} responses, {numeric_n} numeric parseable)', span=4); r3+=1
    hdr(ws3, r3, [2,3,4], ['Bucket','Count','% of Numeric Responses'], bg=TEAL); r3+=1

    bucket_data = []
    for label, condition in Q3_BUCKETS:
        cnt = int(mins_series.apply(condition).sum())
        bucket_data.append((label, cnt))

    for label, cnt in bucket_data:
        lbl(ws3, r3, 2, label)
        dat(ws3, r3, 3, cnt)
        dat(ws3, r3, 4, cnt/numeric_n if numeric_n else 0, '0.0%')
        alt_row(ws3, r3, 3, 2); r3+=1

    r3+=1
    sec(ws3, r3, 2, '📐  Summary Statistics (numeric responses only)', span=4); r3+=1
    hdr(ws3, r3, [2,3], ['Metric','Value (minutes)'], bg=TEAL); r3+=1
    stats_rows = [
        ('Median time saved/week', round(float(mins_series.median()), 0)),
        ('Mean time saved/week', round(float(mins_series.mean()), 0)),
        ('Max reported', round(float(mins_series.max()), 0)),
        ('% reporting 0 min savings', f"{round((mins_series==0).sum()/numeric_n*100,1)}%"),
        ('% reporting 1h+ savings', f"{round((mins_series>=60).sum()/numeric_n*100,1)}%"),
    ]
    for metric, val in stats_rows:
        lbl(ws3, r3, 2, metric)
        dat(ws3, r3, 3, val)
        alt_row(ws3, r3, 2, 2); r3+=1
    r3+=1

    # Thematic/qualitative breakdown
    non_numeric = [v for v in q3_raw if parse_minutes(v) is None]
    qual_themes = {
        'No savings yet / struggling': ['none','0 so far','wasting','more time','cant get','no clue','not sure yet','still learning','brand new','first week','doesnt work'],
        'Uncertain / early stage': ['really don\'t know','no clue','not sure','still learning','first week','brand new','its my first'],
        'Positive qualitative savings': ['hundreds','a lot','much more','lot of time','tons','save me and anyone','ton of time','saves me','saved me hundreds'],
    }
    sec(ws3, r3, 2, '💬  Qualitative / Non-Numeric Themes in Q3', span=4); r3+=1
    hdr(ws3, r3, [2,3,4], ['Theme','Count','Example'], bg=BLUE); r3+=1

    qual_counter = Counter()
    qual_examples = {}
    for val in non_numeric:
        found = False
        for theme, kws in qual_themes.items():
            if any(k in val.lower() for k in kws):
                qual_counter[theme] += 1
                if theme not in qual_examples:
                    qual_examples[theme] = val
                found = True
                break
        if not found:
            qual_counter['Other comments'] += 1

    for theme, cnt in qual_counter.most_common():
        lbl(ws3, r3, 2, theme)
        dat(ws3, r3, 3, cnt)
        ex = qual_examples.get(theme, '')
        ws3.merge_cells(start_row=r3, start_column=4, end_row=r3, end_column=7)
        ec = ws3.cell(row=r3, column=4, value=f'"{ex}"' if ex else '')
        ec.font = Font(name='Arial', size=9, italic=True)
        ec.alignment = Alignment(horizontal='left', wrap_text=True)
        ws3.row_dimensions[r3].height = max(16, min(50, len(ex)//5))
        alt_row(ws3, r3, 6, 2); r3+=1

    # ════════════════════════════════════════════════════════════════════════════
    # SHEET 4: Q4 Experience Themes + Quotes
    # ════════════════════════════════════════════════════════════════════════════
    ws4 = wb.create_sheet('💡 Q4 Experience & Quotes')
    ws4.sheet_view.showGridLines = False
    ws4.column_dimensions['A'].width = 2
    ws4.column_dimensions['B'].width = 32
    ws4.column_dimensions['C'].width = 12
    ws4.column_dimensions['D'].width = 14
    for i in range(5, 10): ws4.column_dimensions[get_column_letter(i)].width = 16

    ws4.merge_cells('B2:H2')
    ws4.cell(row=2, column=2, value='Q4 — User Experience: Themes & Quotes').font = Font(name='Arial', bold=True, size=14, color=NAVY)

    q4_raw = df['Q4_Response'].dropna()
    q4_raw = q4_raw[q4_raw != '[skipped by user]']
    # Filter noise
    noise = {'great','great!','good','great','easy','its ok','amazing','brilliant','fantastic','fast capable surprising',
             'i like them.','Osama Atef','osamaateg330@gmail.com'}
    q4_substantive = q4_raw[q4_raw.str.len() > 30]
    n_q4 = len(q4_raw)
    n_sub = len(q4_substantive)

    r4 = 4
    sec(ws4, r4, 2, f'🏷️  Top Themes in Q4 Experience (n={n_q4} total, {n_sub} substantive responses)', span=6); r4+=1
    hdr(ws4, r4, [2,3,4], ['Theme','Count','% of All Q4 Responses'], bg=BLUE); r4+=1

    theme_counter4 = Counter()
    theme_quotes = {}
    for val in q4_raw:
        themes = classify_themes(val, Q4_THEMES)
        for t in themes:
            theme_counter4[t] += 1
            if t not in theme_quotes:
                theme_quotes[t] = []
            if len(theme_quotes[t]) < 2 and len(val) > 30:
                theme_quotes[t].append(val)

    for theme, cnt in theme_counter4.most_common():
        lbl(ws4, r4, 2, theme)
        dat(ws4, r4, 3, cnt)
        dat(ws4, r4, 4, cnt/n_q4, '0.0%')
        alt_row(ws4, r4, 3, 2); r4+=1
    r4+=1

    sec(ws4, r4, 2, '📣  Representative Quotes by Theme', span=6); r4+=1

    for theme, quotes in theme_quotes.items():
        if not quotes: continue
        # Theme header
        ws4.merge_cells(start_row=r4, start_column=2, end_row=r4, end_column=8)
        tc = ws4.cell(row=r4, column=2, value=f'▶  {theme}')
        tc.font = Font(name='Arial', bold=True, size=10, color=NAVY)
        tc.fill = PatternFill('solid', start_color=PALE)
        tc.alignment = Alignment(horizontal='left', vertical='center')
        ws4.row_dimensions[r4].height = 20
        r4+=1
        for q in quotes:
            ws4.merge_cells(start_row=r4, start_column=2, end_row=r4, end_column=8)
            qc = ws4.cell(row=r4, column=2, value=f'"{q}"')
            qc.font = Font(name='Arial', size=9, italic=True, color='374151')
            qc.fill = PatternFill('solid', start_color='F9FAFB')
            qc.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            ws4.row_dimensions[r4].height = max(40, min(100, len(q)//3))
            r4+=1
        r4+=1

    # ════════════════════════════════════════════════════════════════════════════
    # SHEET 5: Raw Data (no PII)
    # ════════════════════════════════════════════════════════════════════════════
    ws_raw = wb.create_sheet('📋 Raw Data')
    keep_cols = ['Q1_Response','Q2_Response','Q2_Response_Other','Q3_Response',
                 'Q3_Theme','Q4_Response','Q4_Theme','Attribute_1','Attribute_2']
    raw = df[[c for c in keep_cols if c in df.columns]]
    hdr(ws_raw, 1, list(range(1, len(raw.columns)+1)), raw.columns.tolist(), bg=NAVY)
    for ri, row in enumerate(raw.itertuples(index=False), 2):
        for ci, val in enumerate(row, 1):
            c = ws_raw.cell(row=ri, column=ci, value=val if pd.notna(val) else '')
            c.font = Font(name='Arial', size=8)
            if ri % 2 == 0:
                c.fill = PatternFill('solid', start_color=ALT)
    for i, col in enumerate(raw.columns, 1):
        ws_raw.column_dimensions[get_column_letter(i)].width = max(12, min(40, len(col)+4))

    wb.save(output_path)
    print(f'Saved: {output_path}')

    # ── Export stats JSON for PPTX builder
    stats = {
        'total': total,
        'n_q1': n_q1,
        'mean_sat': mean_sat,
        't2b': t2b,
        'b2b': b2b,
        'csat_dist': {str(s): int(vc.get(s,0)) for s in [5,4,3,2,1]},
        'q2_dist': {k: int(v) for k,v in q2_vc.items()},
        'n_q2': n_q2,
        'q2_other_themes': dict(theme_counter.most_common()),
        'n_q3': n_q3,
        'numeric_n': numeric_n,
        'median_mins': float(mins_series.median()),
        'mean_mins': float(mins_series.mean()),
        'pct_zero': round((mins_series==0).sum()/numeric_n*100,1),
        'pct_1h_plus': round((mins_series>=60).sum()/numeric_n*100,1),
        'time_buckets': bucket_data,
        'q4_themes': dict(theme_counter4.most_common()),
        'n_q4': n_q4,
        'q4_quotes': {t: qs[:1] for t, qs in theme_quotes.items() if qs},
    }
    if stats_path:
        with open(stats_path, 'w') as f:
            json.dump(stats, f, indent=2, ensure_ascii=False)
        print(f'Stats JSON: {stats_path}')
    return stats

if __name__ == '__main__':
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument('--input',  required=True)
    ap.add_argument('--output', required=True)
    ap.add_argument('--stats',  default='/tmp/survey_stats.json')
    args = ap.parse_args()
    build(args.input, args.output, args.stats)
