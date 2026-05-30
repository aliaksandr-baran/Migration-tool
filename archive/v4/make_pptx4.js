'use strict';
// =============================================================================
//  HTM → PDIX Presentation v4 — Updated structure per user requirements
// =============================================================================
const pptxgen = require('C:/Users/baran/AppData/Roaming/npm/node_modules/pptxgenjs');
const prs = new pptxgen();
prs.layout = 'LAYOUT_WIDE';

const ROOT = 'C:/Users/baran/my things/Claude desktop work/semestralny projekt 2/';
const IMG = {
  dcs: ROOT + '05_Legacy/prtscr.jpg',
  piv: ROOT + '01_Vstupy/Test obr/test prstscr.png',
  fcc: ROOT + '01_Vstupy/FCC3112/FCC3112.png',
  fcc2: ROOT + '01_Vstupy/FCC3201/FCC3201.png',
};

const C = {
  ink:    '0A1929',
  inkSoft:'132F4C',
  paper:  'FAFAF9',
  paperAlt:'F1F5F9',
  teal:   '0D9488',
  tealD:  '0F766E',
  tealL:  'CCFBF1',
  amber:  'F59E0B',
  amberD: 'D97706',
  amberL: 'FEF3C7',
  red:    'DC2626',
  redL:   'FEE2E2',
  green:  '059669',
  greenL: 'D1FAE5',
  blue:   '2563EB',
  blueL:  'DBEAFE',
  purple: '7C3AED',
  purpleL:'EDE9FE',
  white:  'FFFFFF',
  ink2:   '1E293B',
  slate:  '64748B',
  slateL: 'CBD5E1',
  slateXL:'E2E8F0',
};

const F  = 'Calibri';
const FB = 'Calibri';
const FM = 'Consolas';
const W  = 13.33, H = 7.5;
const TOTAL = 27;

// ───────────────────────────────────────────────────────────────────────────
//  Helpers
// ───────────────────────────────────────────────────────────────────────────
const bg = (s, color) => { s.background = { color }; };

function txt(s, t, x, y, w, h, o={}) {
  s.addText(t, { x, y, w, h, fontFace:F, wrap:true,
    fontSize:14, color:C.ink2, valign:'middle', ...o });
}
function rect(s, x, y, w, h, fill, opacity) {
  const f = opacity !== undefined ? { color:fill, transparency:opacity } : { color:fill };
  s.addShape(prs.ShapeType.rect, { x, y, w, h, fill:f, line:{ type:'none' } });
}
function rr(s, x, y, w, h, fill, border, radius=0.08, lineWidth=1) {
  s.addShape(prs.ShapeType.roundRect, {
    x, y, w, h, rectRadius:radius,
    fill: fill==='none' ? { type:'none' } : { color:fill },
    line: border==='none' ? { type:'none' } : { color:border, width:lineWidth }
  });
}
function line(s, x1, y1, x2, y2, color, width=1.2, dash) {
  const opts = { x:Math.min(x1,x2), y:Math.min(y1,y2),
    w:Math.max(Math.abs(x2-x1), 0.01), h:Math.max(Math.abs(y2-y1), 0.01),
    line:{ color, width } };
  if(dash) opts.line.dashType = dash;
  if(x1>x2 && y1<y2) opts.flipH = true;
  if(x1<x2 && y1>y2) opts.flipV = true;
  s.addShape(prs.ShapeType.line, opts);
}
function ell(s, x, y, w, h, color, opacity) {
  const f = opacity !== undefined ? { color, transparency:opacity } : { color };
  s.addShape(prs.ShapeType.ellipse, { x, y, w, h, fill:f, line:{ type:'none' } });
}

function chromeLight(s, eyebrow, slideNum) {
  rect(s, 0, 0, W, 0.08, C.teal);
  s.addText(eyebrow.toUpperCase(), { x:0.5, y:0.22, w:8.0, h:0.32,
    fontSize:10, bold:true, color:C.teal, fontFace:F });
  s.addText('HTM → PDIX  ·  Refinery Automation', { x:0.5, y:7.08, w:7, h:0.32,
    fontSize:9, color:C.slate, fontFace:F });
  s.addText(slideNum + ' / ' + TOTAL, { x:11.83, y:7.08, w:1.0, h:0.32,
    fontSize:9, color:C.slate, fontFace:F, align:'right' });
}
function chromeDark(s, eyebrow, slideNum) {
  rect(s, 0, 0, W, 0.08, C.teal);
  s.addText(eyebrow.toUpperCase(), { x:0.5, y:0.22, w:8.0, h:0.32,
    fontSize:10, bold:true, color:C.teal, fontFace:F });
  s.addText('HTM → PDIX  ·  Refinery Automation', { x:0.5, y:7.08, w:7, h:0.32,
    fontSize:9, color:C.slateL, fontFace:F });
  s.addText(slideNum + ' / ' + TOTAL, { x:11.83, y:7.08, w:1.0, h:0.32,
    fontSize:9, color:C.slateL, fontFace:F, align:'right' });
}

function title(s, t, color=C.ink) {
  s.addText(t, { x:0.5, y:0.65, w:12.3, h:0.85,
    fontSize:34, bold:true, color, fontFace:F });
}
function subtitle(s, t, color=C.slate) {
  s.addText(t, { x:0.5, y:1.45, w:12.3, h:0.42,
    fontSize:15, italic:true, color, fontFace:F });
}

function sectionSlide(chapter, label, tagline, slideNum) {
  const s = prs.addSlide();
  bg(s, C.ink);
  ell(s, 9.5, -2.5, 6, 6, C.teal, 88);
  ell(s, -1.5, 4.5, 4, 4, C.amber, 90);
  s.addText(chapter, { x:0.6, y:1.4, w:6.5, h:4.5,
    fontSize:280, bold:true, color:C.tealD, fontFace:F });
  s.addText('CHAPTER ' + chapter, { x:6.5, y:2.4, w:6.5, h:0.4,
    fontSize:13, bold:true, color:C.amber, fontFace:F });
  s.addText(label, { x:6.5, y:2.85, w:6.5, h:1.3,
    fontSize:48, bold:true, color:C.white, fontFace:F });
  rect(s, 6.5, 4.2, 1.5, 0.06, C.amber);
  s.addText(tagline, { x:6.5, y:4.4, w:6.5, h:0.9,
    fontSize:18, italic:true, color:C.slateL, fontFace:F });
  s.addText(slideNum + ' / ' + TOTAL, { x:11.83, y:7.08, w:1.0, h:0.32,
    fontSize:9, color:C.slateL, fontFace:F, align:'right' });
  s.addText('HTM → PDIX  ·  Refinery Automation', { x:0.5, y:7.08, w:7, h:0.32,
    fontSize:9, color:C.slateL, fontFace:F });
  return s;
}

// =============================================================================
//  SLIDE 01 — TITLE
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.ink);
  ell(s, -1.5, -1.5, 5.5, 5.5, C.teal, 84);
  ell(s, 10.5, 4.5, 4.5, 4.5, C.amber, 86);
  ell(s, 10.5, -1.5, 3.2, 3.2, C.tealD, 88);

  rect(s, 0, 0, W, 0.08, C.teal);
  s.addText('SEMESTRAL PROJECT  ·  LS 2026', { x:0.7, y:0.85, w:12, h:0.4,
    fontSize:13, bold:true, color:C.amber, fontFace:F });
  s.addText('From Honeywell DCS', { x:0.7, y:1.7, w:12, h:1.2,
    fontSize:60, bold:true, color:C.white, fontFace:F });
  s.addText('to PI Vision', { x:0.7, y:2.85, w:12, h:1.2,
    fontSize:60, bold:true, color:C.teal, fontFace:F });
  rect(s, 0.7, 4.15, 1.6, 0.07, C.amber);
  s.addText('Automated migration of operator screens', { x:0.7, y:4.35, w:12, h:0.6,
    fontSize:22, italic:true, color:C.slateL, fontFace:F });

  s.addText('Ales  ·  Refinery Automation Engineering', { x:0.7, y:6.55, w:7, h:0.4,
    fontSize:13, color:C.slateL, fontFace:F });
  s.addText(TOTAL + ' slides', { x:0.7, y:6.93, w:7, h:0.4,
    fontSize:11, color:C.slate, fontFace:F });
}

// =============================================================================
//  SLIDE 02 — HOOK: THE SCALE OF THE PROBLEM
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Hook  ·  Why this matters', 2);

  s.addText('WHAT DOES IT TAKE TO MIGRATE A REFINERY?', { x:0.5, y:0.75, w:12, h:0.45,
    fontSize:14, bold:true, color:C.slate, fontFace:F });

  // Hero number
  s.addText('350', { x:0.5, y:1.4, w:12.3, h:1.8,
    fontSize:180, bold:true, color:C.teal, fontFace:F, align:'center' });
  s.addText('operator screens', { x:0.5, y:3.2, w:12.3, h:0.6,
    fontSize:24, color:C.slate, fontFace:F, align:'center', italic:true });

  // Three fact cards below
  const facts = [
    { v:'939',  label:'max DOM nodes\nper screen',   col:C.red },
    { v:'689',  label:'KB per\nHTM file',            col:C.amber },
    { v:'8',    label:'nesting levels\nof DIV nodes', col:C.purple },
  ];
  facts.forEach((f, i) => {
    const x = 0.5 + i * 4.28;
    rr(s, x, 4.15, 4.0, 2.55, C.white, C.slateXL, 0.1);
    rect(s, x, 4.15, 4.0, 0.06, f.col);
    txt(s, f.v, x, 4.3, 4.0, 1.2, { fontSize:48, bold:true, color:f.col, align:'center' });
    txt(s, f.label, x, 5.5, 4.0, 1.0, { fontSize:13, color:C.slate, align:'center' });
  });
}

// =============================================================================
//  SLIDE 03 — SECTION DIVIDER: THE PROBLEM
// =============================================================================
sectionSlide('01', 'The Problem', '350 operator screens locked in a legacy system.', 3);

// =============================================================================
//  SLIDE 04 — THE FORMAT GAP (replaces "Two systems")
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Problem  ·  Format gap', 4);
  title(s, 'Two formats, zero compatibility');
  subtitle(s, 'HTM and PDIX speak different languages — no direct import path exists');

  // HTM column
  rr(s, 0.5, 2.15, 5.6, 4.55, C.white, C.red, 0.1);
  rect(s, 0.5, 2.15, 5.6, 0.5, C.red);
  txt(s, 'HTM  ·  Honeywell DCS', 0.5, 2.15, 5.6, 0.5, { fontSize:13, bold:true, color:C.white, align:'center' });

  const htmFeatures = [
    ['Encoding',       'CP-1250 (Slovak)'],
    ['Layout',         'CSS absolute positioning (px)'],
    ['Element types',  'BEHAVIOR token in style'],
    ['Properties',     'hdxproperties attribute'],
    ['Colours',        '6 different formats'],
    ['Data binding',   'Honeywell tag names'],
  ];
  htmFeatures.forEach(([k, v], i) => {
    const y = 2.85 + i * 0.65;
    if(i % 2 === 0) rect(s, 0.6, y, 5.4, 0.65, C.redL);
    txt(s, k, 0.75, y, 1.8, 0.65, { fontSize:12, bold:true, color:C.red });
    txt(s, v, 2.55, y, 3.5, 0.65, { fontSize:11, color:C.ink2 });
  });

  // Arrow in middle
  s.addShape(prs.ShapeType.rightArrow, {
    x:6.25, y:4.15, w:0.85, h:0.55,
    fill:{ color:C.slate }, line:{ type:'none' }
  });
  txt(s, '?', 6.25, 3.6, 0.85, 0.5, { fontSize:28, bold:true, color:C.red, align:'center' });

  // PDIX column
  rr(s, 7.23, 2.15, 5.6, 4.55, C.white, C.teal, 0.1);
  rect(s, 7.23, 2.15, 5.6, 0.5, C.teal);
  txt(s, 'PDIX  ·  PI Vision', 7.23, 2.15, 5.6, 0.5, { fontSize:13, bold:true, color:C.white, align:'center' });

  const pdixFeatures = [
    ['Encoding',       'UTF-8'],
    ['Layout',         'Canvas coordinates (float)'],
    ['Element types',  'SymbolType JSON field'],
    ['Properties',     'Configuration object'],
    ['Colours',        'rgba(r,g,b,a) only'],
    ['Data binding',   'PI tag paths'],
  ];
  pdixFeatures.forEach(([k, v], i) => {
    const y = 2.85 + i * 0.65;
    if(i % 2 === 0) rect(s, 7.33, y, 5.4, 0.65, C.tealL);
    txt(s, k, 7.48, y, 1.8, 0.65, { fontSize:12, bold:true, color:C.tealD });
    txt(s, v, 9.28, y, 3.5, 0.65, { fontSize:11, color:C.ink2 });
  });
}

// =============================================================================
//  SLIDE 05 — MANUAL PITFALLS
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Problem  ·  Manual migration pain', 5);
  title(s, 'Three guaranteed mistakes');
  subtitle(s, 'Every manual conversion produces the same errors');

  const cards = [
    { num:'01', title:'Wrong coordinates', body:'Off by pixels or unit conversions. Errors\naccumulate; the layout drifts.', accent:C.red },
    { num:'02', title:'Wrong colours',     body:'DCS alarm-state colours misread.\nOperators lose critical visual cues.',  accent:C.amber },
    { num:'03', title:'Missing PI tags',   body:'Tag bindings forgotten or mistyped.\nIndicators show nothing at runtime.', accent:C.purple },
  ];
  cards.forEach((c, i) => {
    const x = 0.5 + i * 4.28;
    rr(s, x, 2.2, 4.0, 4.5, C.white, C.slateL, 0.1);
    rect(s, x, 2.2, 0.06, 4.5, c.accent);
    txt(s, c.num, x+0.35, 2.4, 3.6, 0.7, { fontSize:36, bold:true, color:c.accent });
    txt(s, c.title, x+0.35, 3.25, 3.6, 0.6, { fontSize:20, bold:true, color:C.ink });
    rect(s, x+0.35, 3.95, 0.6, 0.04, c.accent);
    txt(s, c.body, x+0.35, 4.1, 3.6, 2.3, { fontSize:13, color:C.slate });
  });
}

// =============================================================================
//  SLIDE 06 — INSIDE ONE HTM FILE
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Problem  ·  HTM anatomy', 6);
  title(s, 'What hides inside one HTM file?');
  subtitle(s, 'A single screen is up to 939 nested DIV nodes — the BEHAVIOR token says what each one is');

  rr(s, 0.5, 2.2, 4.6, 4.5, C.white, C.slateL, 0.1);
  rect(s, 0.5, 2.2, 4.6, 0.55, C.ink);
  txt(s, 'FCC3112.htm', 0.5, 2.2, 4.6, 0.55, { fontSize:14, bold:true, color:C.white, align:'center', fontFace:FM });
  const stats = [['File size','689 KB'],['DIV nodes','939'],['Max nesting','8 levels'],['Encoding','CP-1250'],['Element type','CSS BEHAVIOR']];
  stats.forEach(([k,v], i) => {
    const y = 2.95 + i * 0.7;
    if(i > 0) rect(s, 0.7, y, 4.2, 0.02, C.slateXL);
    txt(s, k, 0.8, y+0.05, 2.0, 0.55, { fontSize:13, color:C.slate });
    txt(s, v, 2.9, y+0.05, 2.1, 0.55, { fontSize:14, bold:true, color:C.ink, align:'right' });
  });

  rr(s, 5.4, 2.2, 7.45, 4.5, C.ink, C.ink, 0.1);
  rect(s, 5.4, 2.2, 7.45, 0.55, C.inkSoft);
  txt(s, 'Source snippet (key parts)', 5.4, 2.2, 7.45, 0.55, { fontSize:13, bold:true, color:C.tealL, align:'center' });
  const code = [
    ['<DIV id="line_001"',                                          C.tealL],
    [' style="',                                                    C.slateL],
    ['   BEHAVIOR:url(#HDXVectorFactory#line);  ← element type',    C.amber],
    ['   position:absolute;',                                       C.slateL],
    ['   left:120px; top:50px;',                                    C.slateL],
    ['   width:80px; height:40px;">',                               C.slateL],
    ['  <DIV id="sub_002"',                                         C.tealL],
    ['   hdxproperties="',                                          C.slateL],
    ['     linecolor:rgb(128,0,0);',                                C.greenL],
    ['     linewidth:2;',                                           C.greenL],
    ['     points:0 0 80 40">',                                     C.greenL],
    ['  </DIV>',                                                    C.tealL],
    ['</DIV>',                                                      C.tealL],
  ];
  code.forEach(([t, col], i) => {
    txt(s, t, 5.6, 2.9 + i*0.27, 7.1, 0.27, { fontSize:11, color:col, fontFace:FM });
  });
}

// =============================================================================
//  SLIDE 07 — SECTION DIVIDER: THE SCREENS
// =============================================================================
sectionSlide('02', 'The Screens', 'What we are migrating — real refinery operator displays.', 7);

// =============================================================================
//  SLIDE 08 — REAL OPERATOR SCREEN (FULL IMAGE)
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.ink);
  chromeDark(s, 'The Screens  ·  Real operator display', 8);
  s.addText('A real screen: FCC 13R103 / 13R101', { x:0.5, y:0.65, w:12.3, h:0.6,
    fontSize:28, bold:true, color:C.white, fontFace:F });
  s.addText('Honeywell DCS  ·  568 symbols  ·  939 DOM nodes  ·  689 KB', { x:0.5, y:1.2, w:12.3, h:0.42,
    fontSize:13, italic:true, color:C.tealL, fontFace:F });
  s.addImage({ path:IMG.fcc, x:0.6, y:1.75, w:12.1, h:5.15 });
}

// =============================================================================
//  SLIDE 09 — ELEMENT BREAKDOWN
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Screens  ·  Element breakdown', 9);
  title(s, '568 elements — at a glance');
  subtitle(s, 'Most of the screen is text + values; vessel shapes (polygons) are the visual challenge');

  const stats = [
    { v:'568', label:'symbols\ntotal',     col:C.ink },
    { v:'188', label:'static\ntext',       col:C.blue },
    { v:'115', label:'live\nvalues',       col:C.green },
    { v:'104', label:'polygons\n(vessels)',col:C.amber },
  ];
  stats.forEach((st, i) => {
    const x = 0.5 + i * 3.2;
    rr(s, x, 2.1, 2.95, 1.55, C.white, C.slateXL, 0.08);
    rect(s, x, 2.1, 2.95, 0.06, st.col);
    txt(s, st.v, x, 2.2, 2.95, 0.9, { fontSize:42, bold:true, color:st.col, align:'center' });
    txt(s, st.label, x, 3.05, 2.95, 0.55, { fontSize:11, color:C.slate, align:'center' });
  });

  const bars = [
    { label:'statictext', count:188, color:C.blue },
    { label:'value',      count:115, color:C.green },
    { label:'polygon',    count:104, color:C.amber },
    { label:'line',       count: 85, color:C.purple },
    { label:'polyline',   count: 45, color:C.tealD },
    { label:'rectangle',  count: 23, color:C.red },
    { label:'other',      count:  8, color:C.slate },
  ];
  const maxC = 200, chartX = 2.8, chartW = 8.3, barH = 0.36, gap = 0.08;
  const startY = 4.05;
  bars.forEach((b, i) => {
    const y = startY + i*(barH+gap);
    const bw = (b.count/maxC) * chartW;
    rect(s, chartX, y, chartW, barH, C.slateXL);
    rect(s, chartX, y, bw, barH, b.color);
    txt(s, b.label, 0.5, y, 2.2, barH, { fontSize:12, color:C.ink, align:'right' });
    txt(s, String(b.count), chartX + bw + 0.1, y, 0.8, barH, { fontSize:12, bold:true, color:b.color });
  });
  rect(s, chartX, startY + bars.length*(barH+gap) - 0.02, chartW, 0.015, C.slate);
}

// =============================================================================
//  SLIDE 10 — TWO SCREENS COMPARED
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Screens  ·  Two real cases', 10);
  title(s, 'Two real screens, same FCC unit');
  subtitle(s, 'Both screens drawn with the same primitives — counts differ by section');

  rr(s, 0.5, 2.1, 5.6, 2.4, C.white, C.slateL, 0.08);
  rect(s, 0.5, 2.1, 5.6, 0.4, C.blue);
  txt(s, 'FCC3112  ·  568 symbols', 0.5, 2.1, 5.6, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  s.addImage({ path:IMG.fcc, x:0.7, y:2.6, w:5.2, h:1.85 });

  rr(s, 7.23, 2.1, 5.6, 2.4, C.white, C.slateL, 0.08);
  rect(s, 7.23, 2.1, 5.6, 0.4, C.teal);
  txt(s, 'FCC3201  ·  303 symbols', 7.23, 2.1, 5.6, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  s.addImage({ path:IMG.fcc2, x:7.43, y:2.6, w:5.2, h:1.85 });

  const rows = [
    ['HTM size',   '689 KB',  '387 KB'],
    ['DOM nodes',  '939',     '533'],
    ['statictext', '188',     '98'],
    ['value',      '115',     '50'],
    ['polygon',    '104',     '56'],
    ['line',       '85',      '47'],
    ['polyline',   '45',      '33'],
    ['PI calculations','7',   '0'],
  ];
  const tableY = 4.65;
  rect(s, 0.5, tableY, 12.35, 0.4, C.ink);
  txt(s, 'Metric',   0.7,  tableY, 4.8, 0.4, { fontSize:12, bold:true, color:C.white });
  txt(s, 'FCC3112',  5.6,  tableY, 3.6, 0.4, { fontSize:12, bold:true, color:C.tealL, align:'center' });
  txt(s, 'FCC3201',  9.2,  tableY, 3.6, 0.4, { fontSize:12, bold:true, color:C.tealL, align:'center' });
  rows.forEach((r, i) => {
    const y = tableY + 0.4 + i * 0.28;
    if(i % 2 === 0) rect(s, 0.5, y, 12.35, 0.28, C.paperAlt);
    txt(s, r[0], 0.7,  y, 4.8, 0.28, { fontSize:11, color:C.slate });
    txt(s, r[1], 5.6,  y, 3.6, 0.28, { fontSize:11, bold:true, color:C.blue,  align:'center' });
    txt(s, r[2], 9.2,  y, 3.6, 0.28, { fontSize:11, bold:true, color:C.tealD, align:'center' });
  });
}

// =============================================================================
//  SLIDE 11 — SECTION DIVIDER: THE TOOL
// =============================================================================
sectionSlide('03', 'The Tool', 'A single Excel macro turns HTM into PDIX.', 11);

// =============================================================================
//  SLIDE 12 — TOOL ARCHITECTURE PIPELINE (no performance panel)
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Tool  ·  Pipeline', 12);
  title(s, 'Pipeline: HTM → PDIX');
  subtitle(s, '6 stages, one Excel file, no installation');

  const stages = [
    { label:'HTM\nfile',          col:C.slate },
    { label:'Read\nCP-1250',      col:C.blue },
    { label:'Pre-parse\nBEHAVIOR',col:C.amber },
    { label:'MSHTML\nDOM',        col:C.purple },
    { label:'Traverse\n+ convert',col:C.teal },
    { label:'Build\nPDIX',        col:C.green },
  ];
  const bw = 1.78, bh = 1.25, y = 2.55, stageGap = 0.27;
  stages.forEach((st, i) => {
    const x = 0.5 + i * (bw + stageGap);
    rr(s, x, y, bw, bh, C.white, st.col, 0.1, 2);
    rect(s, x, y, bw, 0.08, st.col);
    txt(s, st.label, x, y+0.15, bw, bh-0.15, { fontSize:13, bold:true, color:st.col, align:'center' });
    if(i < stages.length - 1) {
      s.addShape(prs.ShapeType.rightArrow, {
        x: x + bw + 0.02, y: y + bh/2 - 0.18, w: 0.23, h: 0.36,
        fill:{ color:C.slate }, line:{ type:'none' }
      });
    }
  });

  // Output panel (wider, fills the bottom)
  rr(s, 0.5, 4.6, 6.15, 2.15, C.greenL, C.green, 0.1);
  rect(s, 0.5, 4.6, 0.07, 2.15, C.green);
  txt(s, 'OUTPUT', 0.7, 4.7, 5.8, 0.35, { fontSize:11, bold:true, color:C.green });
  txt(s, '.pdix  (UTF-8 JSON)', 0.7, 5.15, 5.8, 0.4, { fontSize:14, bold:true, color:C.ink2, fontFace:FM });
  txt(s, 'Report.xlsx  (4-sheet audit trail)', 0.7, 5.6, 5.8, 0.4, { fontSize:14, bold:true, color:C.ink2, fontFace:FM });
  txt(s, 'Summary · Errors · Mapping · TreeView', 0.7, 6.1, 5.8, 0.4, { fontSize:11, color:C.slate });

  // Config panel
  rr(s, 6.88, 4.6, 5.95, 2.15, C.purpleL, C.purple, 0.1);
  rect(s, 6.88, 4.6, 0.07, 2.15, C.purple);
  txt(s, 'CONFIG  ·  Experion.xlsm', 7.08, 4.7, 5.6, 0.35, { fontSize:11, bold:true, color:C.purple });
  txt(s, 'Inputs', 7.08, 5.15, 5.6, 0.35, { fontSize:13, bold:true, color:C.ink2 });
  txt(s, 'Screens', 7.08, 5.5, 5.6, 0.35, { fontSize:13, bold:true, color:C.ink2 });
  txt(s, 'Styles', 7.08, 5.85, 5.6, 0.35, { fontSize:13, bold:true, color:C.ink2 });
  txt(s, 'HDX mappings', 7.08, 6.2, 5.6, 0.35, { fontSize:13, bold:true, color:C.ink2 });
}

// =============================================================================
//  SLIDE 13 — BUILDING BLOCKS
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Tool  ·  Vocabulary', 13);
  title(s, 'PDIX building blocks');
  subtitle(s, 'Six primitive shape types cover ~94% of every screen');

  const items = [
    { name:'line',      col:C.blue,   bg:C.blueL,   draw:(x,y)=>{
      s.addShape(prs.ShapeType.line, { x:x+0.3, y:y+0.55, w:1.7, h:0.6,
        line:{ color:C.blue, width:4 } });
    }},
    { name:'polyline',  col:C.teal,   bg:C.tealL,   draw:(x,y)=>{
      line(s, x+0.25, y+0.85, x+0.65, y+0.5,  C.teal, 4);
      line(s, x+0.65, y+0.5,  x+1.05, y+0.95, C.teal, 4);
      line(s, x+1.05, y+0.95, x+1.45, y+0.55, C.teal, 4);
      line(s, x+1.45, y+0.55, x+1.85, y+1.05, C.teal, 4);
    }},
    { name:'rectangle', col:C.green,  bg:C.greenL,  draw:(x,y)=>{
      s.addShape(prs.ShapeType.rect, { x:x+0.35, y:y+0.45, w:1.7, h:0.85,
        fill:{ color:C.greenL }, line:{ color:C.green, width:2.5 } });
    }},
    { name:'oval',      col:C.amber,  bg:C.amberL,  draw:(x,y)=>{
      s.addShape(prs.ShapeType.ellipse, { x:x+0.4, y:y+0.5, w:1.6, h:0.85,
        fill:{ color:C.amberL }, line:{ color:C.amber, width:2.5 } });
    }},
    { name:'polygon',   col:C.purple, bg:C.purpleL, draw:(x,y)=>{
      s.addShape(prs.ShapeType.hexagon, { x:x+0.4, y:y+0.4, w:1.6, h:1.05,
        fill:{ color:C.purpleL }, line:{ color:C.purple, width:2.5 } });
    }},
    { name:'text / value', col:C.red, bg:C.redL,    draw:(x,y)=>{
      s.addText('123.4', { x:x+0.2, y:y+0.45, w:2.0, h:0.95,
        fontSize:36, bold:true, color:C.red, fontFace:FM, align:'center' });
    }},
  ];
  items.forEach((it, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const x = 0.5 + col * 4.28, y = 2.15 + row * 2.3;
    rr(s, x, y, 4.0, 2.05, C.white, C.slateXL, 0.1);
    rect(s, x, y, 4.0, 0.04, it.col);
    it.draw(x + 0.4, y + 0.25);
    txt(s, it.name, x+2.3, y+0.25, 1.55, 1.55,
      { fontSize:17, bold:true, color:it.col });
  });
}

// =============================================================================
//  SLIDE 14 — PDIX OUTPUT FORMAT
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Tool  ·  Output format', 14);
  title(s, 'PDIX: JSON that PI Vision imports directly');
  subtitle(s, 'One file per screen · UTF-8 · ~361 KB for 568 symbols');

  rr(s, 0.5, 2.1, 6.85, 4.7, C.ink, C.ink, 0.1);
  rect(s, 0.5, 2.1, 6.85, 0.45, C.inkSoft);
  txt(s, 'FCC3112.pdix  (trimmed)', 0.5, 2.1, 6.85, 0.45, { fontSize:12, bold:true, color:C.tealL, align:'center', fontFace:FM });
  const pdixCode = [
    ['{',                                            C.white],
    ['  "Display": {',                               C.tealL],
    ['    "Name": "FCC - 13R103 AND 13R101",',       C.greenL],
    ['    "DisplayProperties": {',                   C.tealL],
    ['      "BackgroundColor": "#000000"',           C.greenL],
    ['    },',                                       C.tealL],
    ['    "Symbols": [',                             C.tealL],
    ['      {',                                      C.white],
    ['        "SymbolType": "rectangle",',           C.amberL],
    ['        "Configuration": {',                   C.tealL],
    ['          "Left": 18.14, "Top": 6.43,',        C.slateL],
    ['          "Width": 144.38,',                   C.slateL],
    ['          "Fill": "rgba(0,0,0,1)"',            C.greenL],
    ['        }',                                    C.tealL],
    ['      }',                                      C.white],
    ['    ]  // 568 entries',                        C.slate],
    ['  }',                                          C.tealL],
    ['}',                                            C.white],
  ];
  pdixCode.forEach(([t, col], i) => {
    txt(s, t, 0.65, 2.7 + i*0.22, 6.6, 0.22, { fontSize:10.5, color:col, fontFace:FM });
  });

  rr(s, 7.5, 2.1, 5.35, 2.2, C.white, C.slateL, 0.1);
  rect(s, 7.5, 2.1, 5.35, 0.4, C.teal);
  txt(s, 'JSON STRUCTURE', 7.5, 2.1, 5.35, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  const layers = [
    ['root',         '{ }',         C.slate],
    ['Display',      'name + bg',   C.blue],
    ['Symbols[ ]',   '568 entries', C.amber],
    ['SymbolType',   'rectangle, line, …', C.green],
    ['Configuration','geom + style',C.purple],
  ];
  layers.forEach(([k, v, col], i) => {
    const y = 2.6 + i * 0.32;
    rect(s, 7.7, y + 0.12, 0.1, 0.1, col);
    txt(s, k, 7.9, y, 1.6, 0.32, { fontSize:12, bold:true, color:C.ink2 });
    txt(s, v, 9.6, y, 3.2, 0.32, { fontSize:11, color:C.slate, italic:true });
  });

  rr(s, 7.5, 4.5, 5.35, 2.3, C.amberL, C.amber, 0.1);
  rect(s, 7.5, 4.5, 0.07, 2.3, C.amber);
  txt(s, 'KEY FACTS', 7.65, 4.6, 5.0, 0.35, { fontSize:11, bold:true, color:C.amberD });
  txt(s, '361 KB output for one full screen', 7.65, 5.0, 5.0, 0.35, { fontSize:12, color:C.ink2 });
  txt(s, 'Direct import into PI Vision', 7.65, 5.35, 5.0, 0.35, { fontSize:12, color:C.ink2 });
  txt(s, 'Single source of truth per display', 7.65, 5.7, 5.0, 0.35, { fontSize:12, color:C.ink2 });
  txt(s, 'Validated round-trip on V4.3', 7.65, 6.05, 5.0, 0.35, { fontSize:12, color:C.ink2 });
  txt(s, 'Slovak-locale decimals: dots only', 7.65, 6.4, 5.0, 0.35, { fontSize:12, color:C.ink2 });
}

// =============================================================================
//  SLIDE 15 — PI TAG BINDING
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Tool  ·  Live data', 15);
  title(s, 'Tag binding & on-screen calculations');
  subtitle(s, 'Live PI data flows from the server through tag lookup and runtime math');

  rr(s, 0.5, 2.2, 5.6, 4.6, C.white, C.slateL, 0.1);
  const stepLabels = [
    ['PI Server', 'spi_vds', C.slate],
    ['PI Tags',   'SFCC13FC2008.PV\nSFCC13FI3298.PV', C.blue],
    ['Calculation','100 × FI3298 / FC2008',           C.amber],
    ['Display',   'value symbol on screen',           C.green],
  ];
  stepLabels.forEach(([k, v, col], i) => {
    const y = 2.45 + i * 0.95;
    rect(s, 0.7, y, 0.06, 0.78, col);
    txt(s, k, 0.85, y, 2.0, 0.36, { fontSize:13, bold:true, color:col });
    txt(s, v, 0.85, y+0.34, 5.0, 0.46, { fontSize:11, color:C.slate, fontFace:FM });
    if(i < 3) {
      s.addShape(prs.ShapeType.downArrow, {
        x:2.8, y:y+0.82, w:0.4, h:0.16,
        fill:{ color:C.slateL }, line:{ type:'none' }
      });
    }
  });

  rr(s, 6.4, 2.2, 6.45, 4.6, C.white, C.slateL, 0.1);
  rect(s, 6.4, 2.2, 6.45, 0.45, C.amber);
  txt(s, 'FCC3112 — 7 PI CALCULATIONS', 6.4, 2.2, 6.45, 0.45, { fontSize:12, bold:true, color:C.white, align:'center' });
  const calcs = [
    ['13FI3298/FC2008', '100 × FI3298 / FC2008'],
    ['13FI4056/FC2008', '100 × FI4056 / FC2008'],
    ['13FI6023/FC2008', '100 × FI6023 / FC2008'],
    ['13LC1058',         'LC1058.PV × 1602 / 1000'],
    ['13LI1115',         'LI1115.PV × 453 / 1000'],
    ['13TI1102-7',       'TI1102 − TI1107'],
    ['13XC1117',         'XC1117.PV × 138 / 1000'],
  ];
  calcs.forEach(([k,v], i) => {
    const y = 2.78 + i * 0.55;
    if(i % 2 === 0) rect(s, 6.5, y, 6.25, 0.55, C.paperAlt);
    txt(s, k, 6.6, y, 2.6, 0.55, { fontSize:11, bold:true, color:C.amberD, fontFace:FM });
    txt(s, v, 9.2, y, 3.5, 0.55, { fontSize:11, color:C.ink2, fontFace:FM });
  });
}

// =============================================================================
//  SLIDE 16 — CODE & DEPLOYMENT
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Tool  ·  Code & deploy', 16);
  title(s, 'Three VBA modules in one Excel file');
  subtitle(s, '2,691 lines of VBA; deploys as a single .xlsm with no installation');

  const mods = [
    { name:'modConfig',             lines:'434',   desc:'Reads 4 Excel config sheets · fills global dictionaries', col:C.purple },
    { name:'modInit_V4',            lines:'360',   desc:'Creates dated output folder · builds blank Report.xlsx',  col:C.teal },
    { name:'MigrationTool_V4_FULL', lines:'1,897', desc:'DOM parse → traverse → convert → emit PDIX',              col:C.blue },
  ];
  mods.forEach((m, i) => {
    const y = 2.15 + i * 1.45;
    rr(s, 0.5, y, 7.5, 1.25, C.white, C.slateL, 0.1);
    rect(s, 0.5, y, 0.07, 1.25, m.col);
    txt(s, m.name, 0.75, y+0.18, 5.5, 0.5, { fontSize:18, bold:true, color:m.col, fontFace:FM });
    txt(s, m.lines + ' lines', 0.75, y+0.7, 5.5, 0.35, { fontSize:12, color:C.slate });
    txt(s, m.desc, 0.75, y+0.95, 6.5, 0.4, { fontSize:11, italic:true, color:C.slate });
    if(i < 2) s.addShape(prs.ShapeType.downArrow, {
      x:4.0, y:y+1.27, w:0.5, h:0.14,
      fill:{ color:C.slateL }, line:{ type:'none' }
    });
  });

  rr(s, 8.3, 2.15, 4.55, 4.7, C.ink, C.ink, 0.1);
  rect(s, 8.3, 2.15, 4.55, 0.45, C.inkSoft);
  txt(s, 'HOW TO USE', 8.3, 2.15, 4.55, 0.45, { fontSize:12, bold:true, color:C.tealL, align:'center' });
  const steps = ['Open Experion.xlsm','Click "Run Migration"','Select HTM file','Wait for completion','Import .pdix into PI Vision'];
  steps.forEach((st, i) => {
    const y = 2.78 + i * 0.78;
    ell(s, 8.5, y, 0.5, 0.5, C.teal);
    txt(s, String(i+1), 8.5, y, 0.5, 0.5, { fontSize:18, bold:true, color:C.white, align:'center' });
    txt(s, st, 9.15, y, 3.6, 0.5, { fontSize:13, color:C.white });
  });
}

// =============================================================================
//  SLIDE 17 — SECTION DIVIDER: KEY TECHNIQUES (renamed from "Tricks")
// =============================================================================
sectionSlide('04', 'Key Techniques', 'How the converter actually thinks — the hard parts.', 17);

// ───────────────────────────────────────────────────────────────────────────
//  Technique slide template (renamed from "Trick")
// ───────────────────────────────────────────────────────────────────────────
function techHead(s, num, total, name, tagline) {
  bg(s, C.paper);
  chromeLight(s, 'Key Techniques  ·  ' + name, 17 + parseInt(num));
  ell(s, 11.7, 0.6, 1.05, 1.05, C.amber);
  s.addText(num, { x:11.7, y:0.6, w:1.05, h:1.05, fontSize:32, bold:true, color:C.white, fontFace:F, align:'center', valign:'middle' });
  txt(s, num + ' / ' + total, 11.7, 1.7, 1.05, 0.3, { fontSize:9, color:C.slate, align:'center' });
  s.addText(name, { x:0.5, y:0.65, w:10.8, h:0.8,
    fontSize:30, bold:true, color:C.ink, fontFace:F });
  s.addText(tagline, { x:0.5, y:1.45, w:10.8, h:0.42,
    fontSize:14, italic:true, color:C.slate, fontFace:F });
}

// =============================================================================
//  SLIDE 18 — TECHNIQUE 1: BEHAVIOR
// =============================================================================
{
  const s = prs.addSlide();
  techHead(s, '1', '6', 'The BEHAVIOR token', 'Element type is embedded in raw HTML — but MSHTML strips it on parse');

  // Problem explanation (full width)
  rr(s, 0.5, 2.1, 12.35, 2.2, C.white, C.slateL, 0.1);
  rect(s, 0.5, 2.1, 0.07, 2.2, C.red);

  txt(s, 'THE PROBLEM', 0.75, 2.2, 4.0, 0.4, { fontSize:12, bold:true, color:C.red });
  txt(s, 'HTM files use a proprietary BEHAVIOR token in CSS to define element types:\nBEHAVIOR:url(#HDXVectorFactory#line)\nBut MSHTML strips this token when building the DOM — the type information is lost.',
    0.75, 2.65, 11.9, 1.5, { fontSize:12, color:C.ink2 });

  // Code showing the token
  rr(s, 0.5, 4.55, 6.0, 2.35, C.ink, C.ink, 0.1);
  rect(s, 0.5, 4.55, 6.0, 0.4, C.inkSoft);
  txt(s, 'HTM SOURCE', 0.5, 4.55, 6.0, 0.4, { fontSize:11, bold:true, color:C.tealL, align:'center' });
  const rawCode = [
    ['<DIV id="line_001"',              C.tealL],
    [' style="',                        C.slateL],
    ['   BEHAVIOR:url(#...#line);',     C.amber],
    ['   position:absolute;',           C.slateL],
    ['   left:120; top:50;">',          C.slateL],
  ];
  rawCode.forEach(([l, col], i) => {
    txt(s, l, 0.7, 5.1 + i*0.32, 5.7, 0.32, { fontSize:12, color:col, fontFace:FM, bold:l.includes('BEHAVIOR') });
  });

  // Solution
  rr(s, 6.75, 4.55, 6.1, 2.35, C.greenL, C.green, 0.1);
  rect(s, 6.75, 4.55, 0.07, 2.35, C.green);
  txt(s, '✓  SOLUTION', 6.95, 4.65, 5.7, 0.4, { fontSize:12, bold:true, color:C.green });
  txt(s, 'PreParseBehaviors() scans the raw\nHTML string BEFORE building the DOM.\n\nBuilds a dictionary:\n{ element_id → element_type }\n\nThis runs first — before MSHTML touches\nthe file.',
    6.95, 5.1, 5.7, 1.7, { fontSize:12, color:C.ink2 });
}

// =============================================================================
//  SLIDE 19 — TECHNIQUE 2: LEAF vs CONTAINER
// =============================================================================
{
  const s = prs.addSlide();
  techHead(s, '2', '6', 'Leaf vs container', 'Every DIV is either a layout box (pass-through) or a leaf that becomes a symbol');

  const containers = [
    { label:'Page',    cx:6.65, cy:2.45 },
    { label:'Group A', cx:3.0,  cy:3.9 },
    { label:'Group B', cx:10.3, cy:3.9 },
  ];
  const leaves = [
    { label:'Rect',   cx:6.65, cy:3.9 },
    { label:'Line 1', cx:1.6,  cy:5.3 },
    { label:'Line 2', cx:4.4,  cy:5.3 },
    { label:'Oval',   cx:10.3, cy:5.3 },
  ];
  const edges = [
    [6.65,2.7, 3.0,3.9], [6.65,2.7, 6.65,3.9], [6.65,2.7, 10.3,3.9],
    [3.0,4.15, 1.6,5.3], [3.0,4.15, 4.4,5.3], [10.3,4.15, 10.3,5.3],
  ];
  edges.forEach(([x1,y1,x2,y2]) => line(s, x1, y1, x2, y2, C.slateL, 1.2));

  containers.forEach(n => {
    rr(s, n.cx-0.9, n.cy-0.27, 1.8, 0.55, C.blueL, C.blue, 0.08, 1.5);
    txt(s, n.label, n.cx-0.9, n.cy-0.27, 1.8, 0.55, { fontSize:13, bold:true, color:C.blue, align:'center' });
  });
  leaves.forEach(n => {
    rr(s, n.cx-0.9, n.cy-0.27, 1.8, 0.55, C.greenL, C.green, 0.08, 1.5);
    txt(s, n.label, n.cx-0.9, n.cy-0.27, 1.8, 0.55, { fontSize:13, bold:true, color:C.green, align:'center' });
    txt(s, '→ PDIX', n.cx-0.9, n.cy+0.3, 1.8, 0.3, { fontSize:9, color:C.green, align:'center', italic:true });
  });

  rr(s, 0.5, 6.15, 6.0, 0.75, C.blueL, C.blue, 0.08);
  txt(s, '■  CONTAINER', 0.7, 6.18, 2.4, 0.32, { fontSize:12, bold:true, color:C.blue });
  txt(s, 'has child DIVs · passes properties down', 0.7, 6.5, 5.7, 0.4, { fontSize:11, color:C.slate });
  rr(s, 6.85, 6.15, 6.0, 0.75, C.greenL, C.green, 0.08);
  txt(s, '■  LEAF', 7.05, 6.18, 2.4, 0.32, { fontSize:12, bold:true, color:C.green });
  txt(s, 'no child DIVs · emits one PDIX symbol', 7.05, 6.5, 5.7, 0.4, { fontSize:11, color:C.slate });
}

// =============================================================================
//  SLIDE 20 — TECHNIQUE 3: PROPERTY INHERITANCE
// =============================================================================
{
  const s = prs.addSlide();
  techHead(s, '3', '6', 'Property inheritance', 'Two rules: colour OVERRIDES from child, rotation ACCUMULATES from parent + child');

  rr(s, 0.5, 2.1, 6.0, 4.7, C.white, C.red, 0.1, 2);
  rect(s, 0.5, 2.1, 6.0, 0.5, C.red);
  txt(s, 'OVERRIDE  ·  colour · fill · line', 0.5, 2.1, 6.0, 0.5, { fontSize:13, bold:true, color:C.white, align:'center' });

  rr(s, 1.0, 2.85, 5.0, 0.75, C.redL, C.red, 0.08, 1.5);
  txt(s, 'Parent', 1.1, 2.9, 2.0, 0.65, { fontSize:12, color:C.slate });
  txt(s, 'colour = RED', 1.1, 2.85, 4.85, 0.75, { fontSize:16, bold:true, color:C.red, align:'right' });
  s.addShape(prs.ShapeType.downArrow, { x:3.25, y:3.7, w:0.5, h:0.25, fill:{color:C.slate}, line:{type:'none'} });
  rr(s, 1.0, 4.05, 5.0, 0.75, C.blueL, C.blue, 0.08, 1.5);
  txt(s, 'Child', 1.1, 4.1, 2.0, 0.65, { fontSize:12, color:C.slate });
  txt(s, 'colour = BLUE', 1.1, 4.05, 4.85, 0.75, { fontSize:16, bold:true, color:C.blue, align:'right' });
  s.addShape(prs.ShapeType.downArrow, { x:3.25, y:4.9, w:0.5, h:0.25, fill:{color:C.slate}, line:{type:'none'} });
  rr(s, 1.0, 5.25, 5.0, 1.4, C.blue, 'none', 0.08);
  txt(s, '✓  RESULT  ·  BLUE', 1.0, 5.25, 5.0, 1.4, { fontSize:22, bold:true, color:C.white, align:'center' });
  txt(s, 'child wins', 1.0, 6.25, 5.0, 0.45, { fontSize:11, italic:true, color:C.blueL, align:'center' });

  rr(s, 6.85, 2.1, 6.0, 4.7, C.white, C.amber, 0.1, 2);
  rect(s, 6.85, 2.1, 6.0, 0.5, C.amber);
  txt(s, 'ACCUMULATE  ·  rotation · offset', 6.85, 2.1, 6.0, 0.5, { fontSize:13, bold:true, color:C.white, align:'center' });
  rr(s, 7.35, 2.85, 5.0, 0.75, C.amberL, C.amber, 0.08, 1.5);
  txt(s, 'Parent', 7.45, 2.9, 2.0, 0.65, { fontSize:12, color:C.slate });
  txt(s, 'rotation = 30°', 7.45, 2.85, 4.85, 0.75, { fontSize:16, bold:true, color:C.amberD, align:'right' });
  s.addShape(prs.ShapeType.downArrow, { x:9.6, y:3.7, w:0.5, h:0.25, fill:{color:C.slate}, line:{type:'none'} });
  rr(s, 7.35, 4.05, 5.0, 0.75, C.amberL, C.amber, 0.08, 1.5);
  txt(s, 'Child', 7.45, 4.1, 2.0, 0.65, { fontSize:12, color:C.slate });
  txt(s, '+ 15°', 7.45, 4.05, 4.85, 0.75, { fontSize:16, bold:true, color:C.amberD, align:'right' });
  s.addShape(prs.ShapeType.downArrow, { x:9.6, y:4.9, w:0.5, h:0.25, fill:{color:C.slate}, line:{type:'none'} });
  rr(s, 7.35, 5.25, 5.0, 1.4, C.amber, 'none', 0.08);
  txt(s, '✓  RESULT  ·  45°', 7.35, 5.25, 5.0, 1.4, { fontSize:22, bold:true, color:C.white, align:'center' });
  txt(s, '30° + 15°', 7.35, 6.25, 5.0, 0.45, { fontSize:11, italic:true, color:C.amberL, align:'center' });
}

// =============================================================================
//  SLIDE 21 — TECHNIQUE 4: COORDINATE MAPPING
// =============================================================================
{
  const s = prs.addSlide();
  techHead(s, '4', '6', 'Coordinate mapping', 'Two different canvases, one uniform scale ratio — no distortion');

  rr(s, 0.5, 2.15, 4.3, 4.0, C.white, C.red, 0.1, 2);
  rect(s, 0.5, 2.15, 4.3, 0.4, C.red);
  txt(s, 'HTM CANVAS', 0.5, 2.15, 4.3, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  txt(s, '1280 × 1024 px', 0.5, 2.6, 4.3, 0.4, { fontSize:11, color:C.slate, italic:true, align:'center' });
  rect(s, 0.9, 3.15, 3.5, 2.7, C.redL);
  rect(s, 1.6, 3.95, 1.5, 0.9, C.red);
  txt(s, '(left,top)', 1.6, 3.6, 1.4, 0.3, { fontSize:9, color:C.red });

  rr(s, 5.05, 2.95, 3.25, 2.4, C.amberL, C.amber, 0.1, 2);
  rect(s, 5.05, 2.95, 3.25, 0.4, C.amber);
  txt(s, 'SCALE  r', 5.05, 2.95, 3.25, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  txt(s, 'r = min(', 5.15, 3.45, 3.05, 0.4, { fontSize:14, color:C.ink, fontFace:FM, align:'center' });
  txt(s, 'W_piv / W_htm,', 5.15, 3.85, 3.05, 0.4, { fontSize:14, color:C.ink, fontFace:FM, align:'center' });
  txt(s, 'H_piv / H_htm', 5.15, 4.25, 3.05, 0.4, { fontSize:14, color:C.ink, fontFace:FM, align:'center' });
  txt(s, ')', 5.15, 4.65, 3.05, 0.4, { fontSize:14, color:C.ink, fontFace:FM, align:'center' });
  txt(s, 'uniform · no distortion', 5.15, 5.0, 3.05, 0.3, { fontSize:10, italic:true, color:C.slate, align:'center' });

  s.addShape(prs.ShapeType.rightArrow, { x:4.85, y:3.95, w:0.18, h:0.36, fill:{color:C.slate}, line:{type:'none'} });
  s.addShape(prs.ShapeType.rightArrow, { x:8.35, y:3.95, w:0.18, h:0.36, fill:{color:C.slate}, line:{type:'none'} });

  rr(s, 8.55, 2.15, 4.3, 4.0, C.white, C.teal, 0.1, 2);
  rect(s, 8.55, 2.15, 4.3, 0.4, C.teal);
  txt(s, 'PI VISION CANVAS', 8.55, 2.15, 4.3, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  txt(s, '1667.68 × 708.66', 8.55, 2.6, 4.3, 0.4, { fontSize:11, color:C.slate, italic:true, align:'center' });
  rect(s, 8.95, 3.15, 3.5, 2.7, C.tealL);
  rect(s, 9.45, 3.85, 1.9, 1.1, C.teal);
  txt(s, '(PIV_LEFT,PIV_TOP)', 8.97, 3.18, 2.6, 0.3, { fontSize:9, color:C.teal });

  rr(s, 0.5, 6.3, 12.35, 0.65, C.ink, 'none', 0.08);
  txt(s, 'X_piv = PIV_LEFT + (offset + left) × r        Y_piv = PIV_TOP + (offset + top) × r',
    0.7, 6.3, 12.0, 0.65, { fontSize:14, bold:true, color:C.white, align:'center', fontFace:FM });
}

// =============================================================================
//  SLIDE 22 — TECHNIQUE 5: COLOUR NORMALISATION
// =============================================================================
{
  const s = prs.addSlide();
  techHead(s, '5', '6', 'Colour normalisation', 'Six input formats collapse to one output: rgba(r,g,b,a)');

  const inputs = [
    ['#c0c0c0',           'hex 6-digit',     C.slate],
    ['#CCC',              'hex 3-digit',     C.slate],
    ['rgb(192,192,192)',  'CSS rgb()',       C.slate],
    ['rgba(0,0,0,1)',     'already valid',   C.slate],
    ['gray',              'CSS colour name', C.slate],
    ['something',         'Honeywell null',  C.slate],
  ];
  const outputs = [
    'rgba(192,192,192,1)',
    'rgba(192,192,192,1)',
    'rgba(192,192,192,1)',
    'rgba(0,0,0,1)',
    'rgba(128,128,128,1)',
    '""    (transparent)',
  ];

  rect(s, 0.5, 2.15, 5.7, 0.4, C.slate);
  txt(s, 'INPUT  ·  6 formats', 0.5, 2.15, 5.7, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  rect(s, 7.15, 2.15, 5.7, 0.4, C.green);
  txt(s, 'OUTPUT  ·  1 format', 7.15, 2.15, 5.7, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });

  inputs.forEach((row, i) => {
    const y = 2.65 + i * 0.62;
    if(i % 2 === 0) rect(s, 0.5, y, 12.35, 0.62, C.paperAlt);
    txt(s, row[0], 0.7, y, 3.5, 0.62, { fontSize:13, bold:true, color:C.ink2, fontFace:FM });
    txt(s, row[1], 4.2, y, 2.0, 0.62, { fontSize:10, color:C.slate, italic:true });
    s.addShape(prs.ShapeType.rightArrow, { x:6.25, y:y+0.2, w:0.7, h:0.22, fill:{color:C.green}, line:{type:'none'} });
    txt(s, outputs[i], 7.15, y, 5.5, 0.62, { fontSize:13, bold:true, color:C.green, fontFace:FM });
  });

  rr(s, 0.5, 6.45, 12.35, 0.5, C.amber, 'none', 0.08);
  txt(s, '⚠  SK locale fix:  FmtDbl(x) = Replace(Format(x, "0.00"), ",", ".")', 0.7, 6.45, 12.0, 0.5,
    { fontSize:12, bold:true, color:C.white, fontFace:FM });
}

// =============================================================================
//  SLIDE 23 — TECHNIQUE 6: LINE BOUNDING BOX
// =============================================================================
{
  const s = prs.addSlide();
  techHead(s, '6', '6', 'Line bounding box', 'A diagonal line still needs Left/Top/Width/Height — plus a margin for the stroke');

  rr(s, 0.5, 2.15, 7.0, 4.7, C.white, C.slateL, 0.1, 2);
  rect(s, 0.5, 2.15, 7.0, 0.4, C.blue);
  txt(s, 'PDIX needs a bounding box', 0.5, 2.15, 7.0, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });

  const bx = 1.0, by = 2.85, bw = 6.0, bh = 3.6;
  rr(s, bx, by, bw, bh, 'none', C.red, 0.06, 1.5);
  line(s, bx+0.5, by+0.5, bx+bw-0.5, by+bh-0.5, C.blue, 5);
  ell(s, bx+0.4, by+0.4, 0.22, 0.22, C.blue);
  ell(s, bx+bw-0.6, by+bh-0.6, 0.22, 0.22, C.blue);
  txt(s, 'P1', bx-0.05, by+0.05, 0.55, 0.35, { fontSize:11, bold:true, color:C.blue });
  txt(s, 'P2', bx+bw-0.5, by+bh-0.5, 0.55, 0.35, { fontSize:11, bold:true, color:C.blue });
  line(s, bx, by, bx, by+0.4, C.amberD, 1.5);
  txt(s, 'margin', bx+0.05, by-0.04, 1.2, 0.3, { fontSize:10, color:C.amberD, italic:true });
  txt(s, 'bounding box (Left, Top, Width, Height)', bx, by+bh+0.05, 5.0, 0.3, { fontSize:10, color:C.red, italic:true });

  rr(s, 7.85, 2.15, 5.0, 2.25, C.amberL, C.amber, 0.1, 2);
  rect(s, 7.85, 2.15, 5.0, 0.4, C.amber);
  txt(s, 'MARGIN FORMULA', 7.85, 2.15, 5.0, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  txt(s, 'margin =', 8.05, 2.7, 4.6, 0.35, { fontSize:13, bold:true, color:C.ink2, fontFace:FM });
  txt(s, 'LINE_PERP_BASE', 8.25, 3.05, 4.6, 0.35, { fontSize:12, color:C.ink2, fontFace:FM });
  txt(s, '+ (StrokeWidth − 1)', 8.25, 3.4, 4.6, 0.35, { fontSize:12, color:C.ink2, fontFace:FM });
  txt(s, '× LINE_PERP_INC', 8.25, 3.75, 4.6, 0.35, { fontSize:12, color:C.ink2, fontFace:FM });

  rr(s, 7.85, 4.55, 5.0, 2.3, C.greenL, C.green, 0.1, 2);
  rect(s, 7.85, 4.55, 5.0, 0.4, C.green);
  txt(s, 'WHY IT MATTERS', 7.85, 4.55, 5.0, 0.4, { fontSize:12, bold:true, color:C.white, align:'center' });
  txt(s, 'Without the margin, a thick stroke would\nbe clipped at the bounding box edge.\n\n+1 px of stroke ≈ 0.38 px of margin.',
    8.05, 5.05, 4.6, 1.6, { fontSize:12, color:C.ink2 });
}

// =============================================================================
//  SLIDE 24 — SECTION DIVIDER: THE RESULTS
// =============================================================================
sectionSlide('05', 'The Results', 'What we have today — and where this can go.', 24);

// =============================================================================
//  SLIDE 25 — RESULTS DASHBOARD (no performance seconds)
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Results  ·  Today', 25);
  title(s, 'Current results: V4.3');
  subtitle(s, '6 of 8 element types implemented · 75% of every screen migrated automatically');

  const kpis = [
    { v:'~75%',  l:'migration rate',          col:C.teal,  bg:C.tealL },
    { v:'6 / 8', l:'element types done',      col:C.blue,  bg:C.blueL },
    { v:'481',   l:'symbols in smoke test',   col:C.green, bg:C.greenL },
    { v:'2,691', l:'lines of VBA code',       col:C.amber, bg:C.amberL },
  ];
  kpis.forEach((k, i) => {
    const x = 0.5 + i * 3.2;
    rr(s, x, 2.15, 2.95, 2.05, k.bg, k.col, 0.1);
    rect(s, x, 2.15, 0.07, 2.05, k.col);
    txt(s, k.v, x, 2.3, 2.95, 1.15, { fontSize:42, bold:true, color:k.col, align:'center' });
    txt(s, k.l, x, 3.4, 2.95, 0.6, { fontSize:12, color:C.slate, align:'center' });
  });

  txt(s, 'FCC3112 outcome:', 0.5, 4.6, 4.0, 0.35, { fontSize:13, bold:true, color:C.ink });
  const total = 528;
  const seg = [
    { v:412, label:'MIGRATED  412 (78%)', col:C.green, tCol:C.white },
    { v: 79, label:'UNSUP  79 (15%)',     col:C.amber, tCol:C.white },
    { v: 26, label:'SKIP 5%',             col:C.purple,tCol:C.white },
    { v: 11, label:'ERR 2%',              col:C.red,   tCol:C.white },
  ];
  let cx = 0.5;
  const barW = 12.35;
  seg.forEach(g => {
    const w = (g.v/total) * barW;
    rect(s, cx, 5.05, w, 0.85, g.col);
    txt(s, g.label, cx, 5.05, w, 0.85, { fontSize: w<2 ? 9 : 13, bold:true, color:g.tCol, align:'center' });
    cx += w;
  });

  rr(s, 0.5, 6.2, 12.35, 0.75, C.greenL, C.green, 0.1);
  rect(s, 0.5, 6.2, 0.07, 0.75, C.green);
  txt(s, '✓  V4.3 SMOKE TEST', 0.7, 6.25, 3.8, 0.35, { fontSize:11, bold:true, color:C.green });
  txt(s, 'Exact match on FCC3112 · 481 symbols · only Display.Name differs (handled via Screens sheet)',
    0.7, 6.55, 12.1, 0.4, { fontSize:11, color:C.slate });
}

// =============================================================================
//  SLIDE 26 — POLYGON CHALLENGE + NEXT STEPS
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.paper);
  chromeLight(s, 'The Results  ·  The hard part', 26);
  title(s, 'Vessel shapes: the 18% we cannot yet migrate');
  subtitle(s, 'FCC3112 has 104 closed 34-point polygons — currently unsupported');

  s.addImage({ path:IMG.fcc, x:0.5, y:2.15, w:6.5, h:4.75 });

  rr(s, 7.25, 2.15, 5.6, 1.95, C.redL, C.red, 0.1);
  rect(s, 7.25, 2.15, 0.07, 1.95, C.red);
  txt(s, 'PROBLEM', 7.45, 2.25, 5.4, 0.35, { fontSize:12, bold:true, color:C.red });
  txt(s, '104 vessel shapes are closed polygons\nwith up to 34 points each. Polygon type\nis not yet implemented in V4.',
    7.45, 2.65, 5.4, 1.35, { fontSize:12, color:C.ink2 });

  rr(s, 7.25, 4.25, 5.6, 1.45, C.greenL, C.green, 0.1);
  rect(s, 7.25, 4.25, 0.07, 1.45, C.green);
  txt(s, 'NEXT STEP', 7.45, 4.35, 5.4, 0.35, { fontSize:12, bold:true, color:C.green });
  txt(s, 'Add polygon type → +18% rate\n→ from 75% to ~93% automatic',
    7.45, 4.7, 5.4, 0.95, { fontSize:12, color:C.ink2 });

  rr(s, 7.25, 5.85, 5.6, 1.05, C.amberL, C.amber, 0.1);
  rect(s, 7.25, 5.85, 0.07, 1.05, C.amber);
  txt(s, '~19%', 7.45, 5.9, 1.6, 1.0, { fontSize:32, bold:true, color:C.amberD });
  txt(s, 'of all symbols\nin both screens', 9.15, 5.9, 3.6, 1.0, { fontSize:11, color:C.slate });
}

// =============================================================================
//  SLIDE 27 — THANK YOU (simple, no pictures)
// =============================================================================
{
  const s = prs.addSlide();
  bg(s, C.ink);
  ell(s, -1.5, -1.5, 5.5, 5.5, C.teal, 84);
  ell(s, 10.5, 4.5, 4.5, 4.5, C.amber, 86);
  rect(s, 0, 0, W, 0.08, C.teal);

  s.addText('Thank you', { x:0.7, y:2.2, w:12, h:1.4,
    fontSize:72, bold:true, color:C.white, fontFace:F, align:'center' });
  rect(s, 5.87, 3.7, 1.6, 0.07, C.amber);
  s.addText('Questions and comments?', { x:0.7, y:3.95, w:12, h:0.7,
    fontSize:26, italic:true, color:C.slateL, fontFace:F, align:'center' });

  s.addText('Ales  ·  Refinery Automation Engineering  ·  Semestral Project LS 2026',
    { x:0.5, y:7.05, w:12.3, h:0.35, fontSize:11, color:C.slate, fontFace:F, align:'center' });
}

// =============================================================================
//  SAVE
// =============================================================================
const outPath = ROOT + 'HTM_to_PDIX_Presentation_v4.pptx';
prs.writeFile({ fileName: outPath })
  .then(() => console.log('Saved: ' + outPath))
  .catch(e => { console.error(e); process.exit(1); });
