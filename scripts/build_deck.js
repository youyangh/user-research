/**
 * Custom Agents CSAT Survey — PowerPoint Deck Builder
 * Usage: NODE_PATH=$(npm root -g) node scripts/build_deck.js --data /tmp/survey_stats.json --output Deck.pptx
 */
const PptxGenJS = require('pptxgenjs');
const fs = require('fs');
const path = require('path');

const args = process.argv.slice(2);
const dataArg = args.indexOf('--data');
const outArg  = args.indexOf('--output');
const DATA_PATH   = dataArg  >= 0 ? args[dataArg+1]  : '/tmp/survey_stats.json';
const OUTPUT_PATH = outArg   >= 0 ? args[outArg+1]   : 'Custom_Agents_CSAT_Deck.pptx';

const stats = JSON.parse(fs.readFileSync(DATA_PATH, 'utf8'));

// ── Palette ──────────────────────────────────────────────────────────────────
const C = {
  navy:    '1E2A4A',
  blue:    '2E5BBA',
  teal:    '0D9488',
  amber:   'D97706',
  red:     'DC2626',
  green:   '16A34A',
  white:   'FFFFFF',
  pale:    'EFF6FF',
  gray:    '6B7280',
  lightBg: 'F8FAFC',
};

const makeShadow = () => ({ type: 'outer', color: '000000', blur: 3, offset: 1, angle: 45, opacity: 0.12 });

const pptx = new PptxGenJS();
pptx.layout = 'LAYOUT_WIDE'; // 13.33 x 7.5
pptx.author = 'Notion Research';
pptx.company = 'Notion';
pptx.subject = 'Custom Agents CSAT Survey Analysis';

// ── Helper: header bar ────────────────────────────────────────────────────────
function addHeader(slide, title, subtitle='') {
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:0.85, fill:{color: C.navy} });
  slide.addText(title, { x:0.4, y:0.1, w:10, h:0.65, fontSize:20, bold:true, color:C.white, fontFace:'Calibri' });
  if (subtitle) {
    slide.addText(subtitle, { x:0.4, y:0.55, w:12, h:0.3, fontSize:11, color:'B0BEC5', fontFace:'Calibri' });
  }
  // slide number placeholder
}

function kpiBox(slide, x, y, label, value, subtext='', accentColor=C.blue) {
  slide.addShape(pptx.ShapeType.rect, { x, y, w:2.8, h:1.5, fill:{color:C.white}, line:{color:'E2E8F0', width:1}, shadow: makeShadow() });
  slide.addShape(pptx.ShapeType.rect, { x, y, w:2.8, h:0.08, fill:{color:accentColor} });
  slide.addText(value, { x, y:y+0.15, w:2.8, h:0.7, fontSize:28, bold:true, color:accentColor, align:'center', fontFace:'Calibri' });
  slide.addText(label, { x, y:y+0.8, w:2.8, h:0.4, fontSize:11, bold:true, color:C.navy, align:'center', fontFace:'Calibri', wrap:true });
  if (subtext) slide.addText(subtext, { x, y:y+1.18, w:2.8, h:0.28, fontSize:9, color:C.gray, align:'center', fontFace:'Calibri' });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 1: Title
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  // Dark gradient background
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color: C.navy} });
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color: '0D9488', transparency:88} });

  // Notion logo area
  slide.addShape(pptx.ShapeType.rect, { x:0.5, y:0.4, w:0.08, h:2.5, fill:{color:C.white, transparency:60} });

  slide.addText('Custom Agents CSAT Survey', {
    x:0.7, y:1.5, w:11, h:1.0,
    fontSize:36, bold:true, color:C.white, fontFace:'Calibri'
  });
  slide.addText('Beta Program — User Satisfaction & Experience Analysis', {
    x:0.7, y:2.5, w:11, h:0.5,
    fontSize:18, color:'90E0D4', fontFace:'Calibri'
  });
  slide.addShape(pptx.ShapeType.rect, { x:0.7, y:3.1, w:3, h:0.04, fill:{color:C.teal} });
  slide.addText(`n = ${stats.total} responses  ·  March – April 2026  ·  Notion Beta Program`, {
    x:0.7, y:3.3, w:10, h:0.4,
    fontSize:12, color:'90A4AE', fontFace:'Calibri'
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 2: Executive Summary
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Executive Summary', 'Custom Agents CSAT — Key Findings');

  // KPI row
  kpiBox(slide, 0.3, 1.0,  'CSAT Score (Mean)',   `${stats.mean_sat}/5`,   '1–5 scale', C.blue);
  kpiBox(slide, 3.3, 1.0,  'Top-2 Box (4–5)',     `${stats.t2b}%`,         'Satisfied + Very Satisfied', C.green);
  kpiBox(slide, 6.3, 1.0,  'Bottom-2 Box (1–2)',  `${stats.b2b}%`,         'Dissatisfied or worse', C.red);
  kpiBox(slide, 9.3, 1.0,  'Total Responses',     `${stats.total}`,        'Beta program users', C.teal);

  // Key findings
  slide.addShape(pptx.ShapeType.rect, { x:0.3, y:2.75, w:12.7, h:0.3, fill:{color:C.pale}, line:{color:'BFDBFE',width:1} });
  slide.addText('Key Findings', { x:0.4, y:2.78, w:5, h:0.25, fontSize:11, bold:true, color:C.navy, fontFace:'Calibri' });

  const findings = [
    `67% satisfaction rate (top-2 box): Most users are satisfied or very satisfied, with a mean CSAT of ${stats.mean_sat}/5.`,
    `Task/Bug Triage (27%) and Knowledge Q&A (22%) are the most popular agent types. "Other" agents reveal diverse DIY use cases.`,
    `Median time saved is 60 min/week; 53% of users save 1+ hour/week. ~18% report zero savings — often due to setup difficulties.`,
    `Top Q4 themes: Positive Experience (45%), Ease of Use/Learning Curve (21%), Feature Requests (21%). Reliability issues affect 15%.`,
    `Critical blocker: First-try document access failures and trigger configuration complexity are the #1 reported pain points.`,
  ];
  findings.forEach((f, i) => {
    slide.addText(`${i+1}.  ${f}`, {
      x:0.4, y:3.1+i*0.63, w:12.5, h:0.55,
      fontSize:11, color:'1E293B', fontFace:'Calibri', wrap:true,
      bullet:false
    });
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 3: Overall CSAT (Q1)
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Q1 — Overall CSAT Score', 'How satisfied/unsatisfied are you with Notion Custom Agents?');

  const dist = stats.csat_dist;
  const total = stats.n_q1;
  const labels     = ['Very Satisfied (5)','Satisfied (4)','Neutral (3)','Dissatisfied (2)','Very Dissatisfied (1)'];
  const scores     = [5, 4, 3, 2, 1];
  const barColors  = [C.green, '4ADE80', C.amber, 'FB923C', C.red];
  const barWidths  = scores.map(s => (dist[s] / total) * 9.5);

  slide.addText('Score Distribution', { x:0.4, y:0.95, w:5, h:0.3, fontSize:12, bold:true, color:C.navy, fontFace:'Calibri' });

  scores.forEach((score, i) => {
    const cnt = dist[score];
    const pct = (cnt / total * 100).toFixed(1);
    const y = 1.35 + i * 0.85;

    slide.addText(labels[i], { x:0.3, y:y+0.1, w:3.0, h:0.5, fontSize:10, color:C.navy, fontFace:'Calibri', align:'right' });
    slide.addShape(pptx.ShapeType.rect, { x:3.5, y:y+0.1, w:barWidths[i], h:0.45, fill:{color:barColors[i]}, shadow: makeShadow() });
    slide.addText(`${cnt} (${pct}%)`, { x:3.5+barWidths[i]+0.1, y:y+0.1, w:2, h:0.45, fontSize:10, color:C.gray, fontFace:'Calibri' });
  });

  // Summary callouts
  slide.addShape(pptx.ShapeType.rect, { x:0.3, y:5.7, w:3.8, h:1.4, fill:{color:C.white}, line:{color:'BFDBFE',width:1}, shadow: makeShadow() });
  slide.addText('Top-2 Box\n(Satisfied + Very Satisfied)', { x:0.4, y:5.8, w:3.6, h:0.5, fontSize:10, color:C.navy, fontFace:'Calibri', align:'center', wrap:true });
  slide.addText(`${stats.t2b}%`, { x:0.4, y:6.2, w:3.6, h:0.6, fontSize:30, bold:true, color:C.green, fontFace:'Calibri', align:'center' });

  slide.addShape(pptx.ShapeType.rect, { x:4.5, y:5.7, w:3.8, h:1.4, fill:{color:C.white}, line:{color:'BFDBFE',width:1}, shadow: makeShadow() });
  slide.addText('Bottom-2 Box\n(Dissatisfied or worse)', { x:4.6, y:5.8, w:3.6, h:0.5, fontSize:10, color:C.navy, fontFace:'Calibri', align:'center', wrap:true });
  slide.addText(`${stats.b2b}%`, { x:4.6, y:6.2, w:3.6, h:0.6, fontSize:30, bold:true, color:C.red, fontFace:'Calibri', align:'center' });

  slide.addShape(pptx.ShapeType.rect, { x:8.7, y:5.7, w:3.8, h:1.4, fill:{color:C.white}, line:{color:'BFDBFE',width:1}, shadow: makeShadow() });
  slide.addText('Mean Score', { x:8.8, y:5.8, w:3.6, h:0.5, fontSize:10, color:C.navy, fontFace:'Calibri', align:'center' });
  slide.addText(`${stats.mean_sat}/5`, { x:8.8, y:6.2, w:3.6, h:0.6, fontSize:30, bold:true, color:C.blue, fontFace:'Calibri', align:'center' });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 4: Agent Types (Q2)
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Q2 — Agent Types Being Built', 'Which type of Custom Agents are you building?');

  const q2 = stats.q2_dist;
  const n2 = stats.n_q2;
  const barColor2 = [C.blue, C.teal, C.amber, '8B5CF6', C.red];
  const q2Entries = Object.entries(q2);

  slide.addText(`n = ${n2} responses (${239-n2} skipped)`, { x:0.4, y:0.92, w:6, h:0.25, fontSize:9, color:C.gray, fontFace:'Calibri' });
  slide.addText('% of respondents who answered', { x:0.4, y:1.1, w:8, h:0.3, fontSize:11, bold:true, color:C.navy, fontFace:'Calibri' });

  q2Entries.forEach(([agent, cnt], i) => {
    const pct = cnt / n2;
    const barW = pct * 9;
    const y = 1.55 + i * 0.95;
    slide.addText(agent, { x:0.3, y:y+0.12, w:3.2, h:0.5, fontSize:10, color:C.navy, fontFace:'Calibri', align:'right' });
    slide.addShape(pptx.ShapeType.rect, { x:3.6, y:y+0.12, w:barW, h:0.5, fill:{color:barColor2[i]}, shadow: makeShadow() });
    slide.addText(`${cnt} (${(pct*100).toFixed(1)}%)`, { x:3.7+barW, y:y+0.12, w:2.5, h:0.5, fontSize:10, color:C.gray, fontFace:'Calibri' });
  });

  // Callout: Other themes
  slide.addShape(pptx.ShapeType.rect, { x:0.3, y:6.0, w:12.7, h:1.1, fill:{color:C.white}, line:{color:'E2E8F0',width:1}, shadow: makeShadow() });
  slide.addText('💡  "Other" agent types (n=29) span: Writing/Content (7), Personal Productivity (7), Automation/Workflow (6), Data/Databases (6), Research (5) — indicating strong DIY demand beyond preset templates.', {
    x:0.5, y:6.1, w:12.3, h:0.9,
    fontSize:10, color:C.navy, fontFace:'Calibri', wrap:true, italic:false
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 5: Q2 "Other" Themes
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Q2 "Other" — Thematic Analysis', 'What custom agent types are users building beyond presets?');

  const themes = stats.q2_other_themes;
  const nOther = 29;
  const themeColors = [C.blue, C.teal, C.amber, '8B5CF6', C.red, C.green, C.gray];
  const entries = Object.entries(themes);

  slide.addText(`n = ${nOther} "Other" responses`, { x:0.4, y:0.95, w:5, h:0.25, fontSize:9, color:C.gray, fontFace:'Calibri' });

  entries.forEach(([theme, cnt], i) => {
    const pct = cnt / nOther;
    const barW = pct * 9;
    const y = 1.3 + i * 0.74;
    slide.addText(theme, { x:0.3, y:y+0.08, w:3.4, h:0.45, fontSize:10, color:C.navy, fontFace:'Calibri', align:'right' });
    slide.addShape(pptx.ShapeType.rect, { x:3.8, y:y+0.08, w: Math.max(0.15, barW), h:0.45, fill:{color:themeColors[i]}, shadow: makeShadow() });
    slide.addText(`${cnt} (${(pct*100).toFixed(1)}%)`, { x:3.9+Math.max(0.15,barW), y:y+0.08, w:2.5, h:0.45, fontSize:10, color:C.gray, fontFace:'Calibri' });
  });

  slide.addShape(pptx.ShapeType.rect, { x:0.3, y:6.55, w:12.7, h:0.65, fill:{color:C.pale}, line:{color:'BFDBFE',width:1} });
  slide.addText('Insight: Writing/Content & Personal Productivity tie as top "Other" categories — users are creatively extending agents into personal and creative workflows Notion never explicitly marketed.', {
    x:0.5, y:6.58, w:12.3, h:0.6,
    fontSize:9, color:C.navy, fontFace:'Calibri', italic:true, wrap:true
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 6: Time Savings (Q3)
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Q3 — Time Savings per Week', 'How much time does this custom agent save you every week?');

  const buckets = stats.time_buckets;
  const nNum = stats.numeric_n;
  const bucketColors = [C.red, C.amber, C.teal, C.blue, '7C3AED', C.green];

  slide.addText(`n = ${stats.n_q3} responses (${nNum} numeric, ${stats.n_q3-nNum} qualitative)`, {
    x:0.4, y:0.92, w:8, h:0.25, fontSize:9, color:C.gray, fontFace:'Calibri'
  });

  // Left: bar chart
  slide.addText('Distribution (numeric responses)', { x:0.3, y:1.2, w:7, h:0.3, fontSize:11, bold:true, color:C.navy, fontFace:'Calibri' });
  buckets.forEach(([label, cnt], i) => {
    const pct = cnt / nNum;
    const barW = Math.max(0.15, pct * 6.5);
    const y = 1.6 + i * 0.74;
    slide.addText(label, { x:0.2, y:y+0.08, w:2.8, h:0.45, fontSize:9, color:C.navy, fontFace:'Calibri', align:'right' });
    slide.addShape(pptx.ShapeType.rect, { x:3.1, y:y+0.08, w:barW, h:0.45, fill:{color:bucketColors[i]}, shadow: makeShadow() });
    slide.addText(`${cnt} (${(pct*100).toFixed(0)}%)`, { x:3.2+barW, y:y+0.08, w:2.2, h:0.45, fontSize:9, color:C.gray, fontFace:'Calibri' });
  });

  // Right: KPI summary
  slide.addShape(pptx.ShapeType.rect, { x:8.8, y:1.1, w:4.2, h:5.0, fill:{color:C.white}, line:{color:'E2E8F0',width:1}, shadow: makeShadow() });
  slide.addText('Key Stats', { x:9.0, y:1.2, w:4.0, h:0.35, fontSize:12, bold:true, color:C.navy, fontFace:'Calibri', align:'center' });

  const statRows = [
    ['Median', `${stats.median_mins} min/wk`],
    ['Mean*', `${Math.round(stats.mean_mins)} min/wk`],
    ['1h+ savings', `${stats.pct_1h_plus}%`],
    ['Zero savings', `${stats.pct_zero}%`],
  ];
  statRows.forEach(([k,v], i) => {
    slide.addText(k, { x:9.0, y:1.7+i*0.85, w:2, h:0.5, fontSize:10, color:C.gray, fontFace:'Calibri', align:'right' });
    slide.addText(v, { x:11.1, y:1.7+i*0.85, w:1.8, h:0.5, fontSize:16, bold:true, color:C.blue, fontFace:'Calibri', align:'left' });
  });
  slide.addText('*Mean skewed by outliers (e.g. 1200 min reported)', { x:8.9, y:5.15, w:4.0, h:0.6, fontSize:8, color:C.gray, fontFace:'Calibri', wrap:true, italic:true });

  slide.addShape(pptx.ShapeType.rect, { x:0.3, y:6.55, w:8.2, h:0.65, fill:{color:C.pale}, line:{color:'BFDBFE',width:1} });
  slide.addText('53% of users report saving 1+ hour/week. Key qualitative themes: "no savings yet due to setup issues" and "saves hundreds of minutes of manual audit."', {
    x:0.5, y:6.58, w:7.8, h:0.6, fontSize:9, color:C.navy, fontFace:'Calibri', italic:true, wrap:true
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 7: Q4 Experience Themes
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Q4 — Experience Themes', 'Describe your experience with Custom Agents so far');

  const themes4 = stats.q4_themes;
  const n4 = stats.n_q4;
  const themeColors4 = [C.green, C.amber, C.blue, C.gray, C.red, '7C3AED', C.teal, '374151'];
  const entries4 = Object.entries(themes4);

  slide.addText(`n = ${n4} responses`, { x:0.4, y:0.92, w:5, h:0.25, fontSize:9, color:C.gray, fontFace:'Calibri' });

  entries4.forEach(([theme, cnt], i) => {
    const pct = cnt / n4;
    const barW = Math.max(0.2, pct * 9.5);
    const y = 1.25 + i * 0.72;
    slide.addText(theme, { x:0.2, y:y+0.08, w:3.4, h:0.45, fontSize:10, color:C.navy, fontFace:'Calibri', align:'right' });
    slide.addShape(pptx.ShapeType.rect, { x:3.7, y:y+0.08, w:barW, h:0.45, fill:{color:themeColors4[i]}, shadow: makeShadow() });
    slide.addText(`${cnt} (${(pct*100).toFixed(0)}%)`, { x:3.8+barW, y:y+0.08, w:2.5, h:0.45, fontSize:10, color:C.gray, fontFace:'Calibri' });
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 8: Representative Quotes
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Q4 — Representative Quotes', 'Verbatim feedback from beta users');

  const quoteData = [
    { theme: 'Permissions & Access', color: '7C3AED', text: 'The agents are consistently FAILING to access / read attached documents on the first try from trigger … The first try failure to access/read documents is a HUGE BLOCKER for us scaling up custom agents.' },
    { theme: 'Feature Requests', color: C.blue, text: "The triggers are confusing/limited. I want to limit how often it runs when docs are updated but don't have the ability to set up AND/OR conditions." },
    { theme: 'Positive Experience', color: C.green, text: 'overall excellent except for its unwillingness to actually process my tasks at scale.' },
    { theme: 'Ease of Use', color: C.amber, text: "It's taken me a while to figure out how to work with them in the best way. I still can't figure out how to get them to run after a property has been updated." },
    { theme: 'Cost Concerns', color: C.red, text: "I wish it would be included in the Business subscription later on, because since the normal Notion AI changed, I have to use agents now, and I can't afford credits when Beta mode is over." },
  ];

  quoteData.forEach((q, i) => {
    const y = 1.05 + i * 1.15;
    slide.addShape(pptx.ShapeType.rect, { x:0.3, y, w:0.06, h:0.95, fill:{color:q.color} });
    slide.addShape(pptx.ShapeType.rect, { x:0.45, y, w:12.5, h:0.95, fill:{color:C.white}, line:{color:'E2E8F0',width:1}, shadow: makeShadow() });
    slide.addText(q.theme, { x:0.55, y:y+0.04, w:3, h:0.25, fontSize:9, bold:true, color:q.color, fontFace:'Calibri' });
    slide.addText(`"${q.text}"`, { x:0.55, y:y+0.26, w:12.2, h:0.62, fontSize:9.5, color:'374151', fontFace:'Calibri', italic:true, wrap:true });
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 9: Recommendations
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.lightBg} });
  addHeader(slide, 'Recommendations', 'Prioritized actions based on survey findings');

  const recs = [
    { priority:'P0', color: C.red, title:'Fix Document Access on First-Try Trigger', body:'The first-try failure to read/access attached documents is a confirmed scaling blocker. Prioritize a reliability fix before widening the beta.' },
    { priority:'P1', color: C.amber, title:'Simplify Trigger Configuration', body:'Trigger setup (AND/OR conditions, property change detection) is the #1 reported source of confusion. Invest in better trigger UX and documentation.' },
    { priority:'P1', color: C.blue, title:'Address Permission & Access Model Complexity', body:'Multiple users report confusion around sharing agent-accessible pages with others. Clarify and simplify the permission model.' },
    { priority:'P2', color: C.teal, title:'Provide Sandbox/Undo Mode', body:'Several users feel anxious deploying agents without an undo mechanism. A sandbox or preview mode would lower the barrier to experimentation.' },
    { priority:'P2', color: '7C3AED', title:'Plan Pricing Transparency Post-Beta', body:'Credit cost anxiety is already appearing in feedback. Communicate a clear post-beta pricing structure to retain engaged users.' },
  ];

  recs.forEach((r, i) => {
    const y = 1.05 + i * 1.1;
    slide.addShape(pptx.ShapeType.rect, { x:0.3, y, w:0.75, h:0.75, fill:{color:r.color}, shadow: makeShadow() });
    slide.addText(r.priority, { x:0.3, y:y+0.1, w:0.75, h:0.55, fontSize:13, bold:true, color:C.white, fontFace:'Calibri', align:'center' });
    slide.addShape(pptx.ShapeType.rect, { x:1.2, y, w:11.7, h:0.75, fill:{color:C.white}, line:{color:'E2E8F0',width:1}, shadow: makeShadow() });
    slide.addText(r.title, { x:1.35, y:y+0.04, w:11.4, h:0.3, fontSize:11, bold:true, color:C.navy, fontFace:'Calibri' });
    slide.addText(r.body,  { x:1.35, y:y+0.34, w:11.4, h:0.38, fontSize:9.5, color:'374151', fontFace:'Calibri', wrap:true });
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 10: Methodology
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = pptx.addSlide();
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:'100%', h:'100%', fill:{color:C.navy} });
  slide.addText('Appendix — Methodology', { x:0.6, y:1.5, w:12, h:0.8, fontSize:28, bold:true, color:C.white, fontFace:'Calibri' });
  const rows = [
    ['Survey', 'In-product Sprig CSAT survey triggered on Custom Agents usage'],
    ['Trigger event', 'thread_history_loaded — fired after user interacted with an agent'],
    ['Collection period', 'March – April 2026 (30-day window)'],
    ['Total responses', `${stats.total} (n=${stats.n_q1} answered Q1)`],
    ['Q1 scale', '1 (Very Dissatisfied) – 5 (Very Satisfied)'],
    ['Q3 parsing', 'Numeric values extracted via regex; hours converted to minutes; text-only qualitative'],
    ['Q4 themes', 'Keyword-based thematic classification; responses ≥30 chars treated as substantive'],
    ['PII', 'Visitor IDs and User IDs retained internally; not included in this report'],
  ];
  rows.forEach(([k, v], i) => {
    const y = 2.5 + i * 0.47;
    slide.addText(k+':', { x:0.8, y, w:3, h:0.4, fontSize:10, bold:true, color:'90E0D4', fontFace:'Calibri' });
    slide.addText(v,    { x:3.9, y, w:9, h:0.4, fontSize:10, color:C.white, fontFace:'Calibri', wrap:true });
  });
}

// ── Save
pptx.writeFile({ fileName: OUTPUT_PATH })
  .then(() => console.log(`Saved: ${OUTPUT_PATH}`))
  .catch(e => { console.error(e); process.exit(1); });
