import fs from 'node:fs/promises';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { Presentation, PresentationFile } from '@oai/artifact-tool';
const layoutHelpers = await import(pathToFileURL('C:/Users/kethi/.codex/plugins/cache/openai-primary-runtime/presentations/26.1221.11919/skills/presentations/container_tools/native_layout_slots.mjs').href);
const presentationUtils = await import(pathToFileURL('C:/Users/kethi/.codex/plugins/cache/openai-primary-runtime/presentations/26.1221.11919/skills/presentations/container_tools/artifact_tool_utils.mjs').href);
const { defineLayoutSlot, fillLayoutSlot, addSlideNumber } = layoutHelpers;
const { resolvePresentationFont } = presentationUtils;

const root = 'C:/Users/kethi/Documents/Codex/2026-12-29/c-users-kethi-documents-codex-2026-2';
const build = path.join(root, 'work', 'powerguard_pptx_build');
const font = resolvePresentationFont();
const C = {
  navy: '#102538', navy2: '#19364B', ink: '#1B2C3A', muted: '#718291',
  green: '#18A77A', blue: '#3686E8', lime: '#B9EB64', pale: '#EAF8F3',
  paleBlue: '#EAF2FF', bg: '#F4F7F8', white: '#FFFFFF', line: '#E0E8EC',
  yellow: '#F5B84B', darkGreen: '#0C7756', softNavy: '#DCE8EE',
};
const p = Presentation.create({ slideSize: { width: 1280, height: 720 } });
const master = p.masters.add('PowerGuard body master');
const layout = p.layouts.add('PowerGuard title and subtitle');
layout.setParentLayoutId(master.id);
const titleSlot = defineLayoutSlot(layout, {
  name: 'Slide title', type: 'title', index: 0,
  position: { left: 66, top: 42, width: 1120, height: 48 },
  style: { typeface: font, fontSize: '30pt', bold: true, color: C.navy, insets: 0, autoFit: 'shrinkText' },
});
const subtitleSlot = defineLayoutSlot(layout, {
  name: 'Subtitle', type: 'subtitle', index: 1,
  position: { left: 68, top: 96, width: 1100, height: 40 },
  style: { typeface: font, fontSize: '14pt', color: C.muted, insets: 0, autoFit: 'shrinkText' },
});
master.shapes.add({
  name: 'Footer rule', geometry: 'line', position: { left: 64, top: 668, width: 1152, height: 0 },
  fill: 'none', line: { style: 'solid', fill: C.line, width: 1 },
});
const footer = master.shapes.add({
  name: 'Footer brand', geometry: 'textbox', position: { left: 66, top: 677, width: 310, height: 20 },
  fill: 'none', line: { style: 'solid', fill: 'none', width: 0 },
});
footer.text = 'POWERGUARD AI  /  PRODUCT OVERVIEW';
footer.text.style = { typeface: font, fontSize: '8.5pt', bold: true, color: C.muted, insets: 0, verticalAlignment: 'middle' };
addSlideNumber(master, {
  name: 'Page number', position: { left: 1180, top: 677, width: 34, height: 20 },
  style: { typeface: font, fontSize: '9pt', color: C.muted, alignment: 'right', verticalAlignment: 'middle', insets: 0 },
});

function shape(slide, name, geometry, x, y, w, h, fill = 'none', lineFill = 'none', lineWidth = 0, radius) {
  return slide.shapes.add({
    name, geometry, position: { left: x, top: y, width: w, height: h }, fill,
    line: { style: 'solid', fill: lineFill, width: lineWidth },
    ...(radius ? { borderRadius: radius } : {}),
  });
}
function text(slide, name, value, x, y, w, h, size = 16, color = C.ink, bold = false, opts = {}) {
  const s = shape(slide, name, 'textbox', x, y, w, h, 'none', 'none', 0);
  s.text = value;
  s.text.style = {
    typeface: font, fontSize: `${size}pt`, color, bold,
    alignment: opts.align || 'left', verticalAlignment: opts.valign || 'top',
    insets: 0, autoFit: 'shrinkText', wrap: 'square',
    ...(opts.italic ? { italic: true } : {}),
  };
  return s;
}
function bodySlide(title, subtitle) {
  const s = p.slides.add({ layoutId: layout.id, background: { fill: C.bg } });
  fillLayoutSlot(s, titleSlot, title);
  fillLayoutSlot(s, subtitleSlot, subtitle);
  return s;
}
function panel(slide, x, y, w, h, title, body, accent = C.green, bodySize = 15) {
  shape(slide, `${title} panel`, 'roundRect', x, y, w, h, C.white, C.line, 1, 16);
  shape(slide, `${title} accent`, 'rect', x, y + 18, 5, h - 36, accent, 'none', 0, 2);
  text(slide, `${title} heading`, title, x + 22, y + 19, w - 42, 26, 16, C.navy, true);
  text(slide, `${title} copy`, body, x + 22, y + 57, w - 42, h - 72, bodySize, C.ink, false);
}
function pill(slide, label, x, y, w, fill, color) {
  shape(slide, `${label} pill`, 'roundRect', x, y, w, 28, fill, 'none', 0, 14);
  text(slide, `${label} text`, label, x + 8, y + 5, w - 16, 18, 9, color, true, { align: 'center', valign: 'middle' });
}
function addLogo(slide, x, y, scale = 1, dark = false) {
  const box = 86 * scale;
  shape(slide, 'PowerGuard logo tile', 'roundRect', x, y, box, box, C.green, 'none', 0, 22 * scale);
  const ox = x + 17 * scale, oy = y + 10 * scale;
  slide.shapes.add({
    name: 'Editable shield mark', geometry: 'custom',
    position: { left: ox, top: oy, width: 52 * scale, height: 64 * scale },
    fill: 'none', line: { style: 'solid', fill: dark ? C.navy : C.white, width: 2.8 * scale },
    customPaths: [{ width: 52, height: 64, commands: [
      { moveTo: { x: 26, y: 2 } }, { lineTo: { x: 48, y: 10 } }, { lineTo: { x: 48, y: 30 } },
      { lineTo: { x: 43, y: 44 } }, { lineTo: { x: 26, y: 60 } }, { lineTo: { x: 9, y: 44 } },
      { lineTo: { x: 4, y: 30 } }, { lineTo: { x: 4, y: 10 } }, { close: {} },
    ] }],
  });
  slide.shapes.add({
    name: 'Editable energy bolt', geometry: 'custom',
    position: { left: x + 31 * scale, top: y + 22 * scale, width: 25 * scale, height: 40 * scale },
    fill: dark ? C.navy : C.white, line: { style: 'solid', fill: 'none', width: 0 },
    customPaths: [{ width: 25, height: 40, commands: [
      { moveTo: { x: 15, y: 1 } }, { lineTo: { x: 2, y: 22 } }, { lineTo: { x: 11, y: 22 } },
      { lineTo: { x: 9, y: 39 } }, { lineTo: { x: 23, y: 16 } }, { lineTo: { x: 14, y: 16 } }, { close: {} },
    ] }],
  });
}
function note(slide, value) { slide.speakerNotes.text = value; }

// 1. Cover
{
  const s = p.slides.add({ background: { fill: C.navy } });
  shape(s, 'Cover right field', 'rect', 856, 0, 424, 720, C.navy2, 'none', 0);
  shape(s, 'Cover green accent', 'rect', 856, 0, 8, 720, C.green, 'none', 0);
  addLogo(s, 82, 74, 1.0, true);
  text(s, 'Cover brand', 'POWERGUARD AI', 187, 88, 420, 24, 12, C.lime, true);
  text(s, 'Cover title', 'Understand your\nelectricity use', 82, 224, 740, 132, 37, C.white, true);
  text(s, 'Cover subtitle', 'A household analyzer for meter readings, bill estimates, and appliance insights', 84, 382, 690, 62, 19, '#C7D7E1', false);
  pill(s, 'PRODUCT OVERVIEW', 84, 489, 152, '#24475A', '#B8D9E7');
  text(s, 'Cover audience', 'PowerGuard AI · Smart Electricity Usage Analyzer', 84, 642, 610, 20, 10, '#9BB3C1', false);
  // Editable chart and meter illustration on the cover.
  shape(s, 'Cover illustration card', 'roundRect', 918, 112, 276, 458, '#112C40', '#31536A', 1, 24);
  text(s, 'Cover illustration heading', 'HOUSEHOLD LOAD', 946, 144, 215, 22, 10, '#A9C3D1', true);
  shape(s, 'Cover meter face', 'ellipse', 979, 205, 152, 152, '#183B50', '#4E758B', 2);
  shape(s, 'Cover meter center', 'ellipse', 1027, 253, 56, 56, C.green, 'none', 0);
  text(s, 'Cover meter unit', 'kWh', 1027, 270, 56, 20, 12, C.navy, true, { align: 'center' });
  const bars = [92, 126, 108, 171, 151];
  bars.forEach((h, i) => shape(s, `Cover trend bar ${i+1}`, 'roundRect', 953 + i*42, 506-h, 22, h, i===3 ? C.lime : C.blue, 'none', 0, 8));
  text(s, 'Cover illustration label', 'Measure  /  Compare  /  Adjust', 947, 526, 222, 24, 11, '#D5E4EA', true, { align: 'center' });
  note(s, 'Introduce PowerGuard AI as a local prototype for understanding household electricity use. Sample figures elsewhere in this deck are demonstration values, not live meter data.');
}

// 2. Product workflow
{
  const s = bodySlide('A clear workflow connects readings to action', 'Households can start with a meter reading and use the result without hardware integration');
  const xs = [68, 363, 658, 953];
  const steps = [
    ['01', 'Enter a reading', 'Add current and previous meter values, or enter units from a bill.'],
    ['02', 'Compare periods', 'Calculate kWh and daily average across the entered billing days.'],
    ['03', 'Estimate costs', 'Apply the household’s editable slab rates and fixed charge.'],
    ['04', 'Choose a change', 'Review appliance estimates and test a what-if reduction.'],
  ];
  steps.forEach((a, i) => {
    shape(s, `Workflow panel ${i+1}`, 'roundRect', xs[i], 205, 250, 226, C.white, C.line, 1, 16);
    text(s, `Workflow step ${i+1}`, a[0], xs[i]+20, 224, 44, 30, 18, C.green, true);
    text(s, `Workflow title ${i+1}`, a[1], xs[i]+20, 272, 210, 28, 16, C.navy, true);
    text(s, `Workflow description ${i+1}`, a[2], xs[i]+20, 315, 207, 82, 12.5, C.ink, false);
    if (i < 3) shape(s, `Workflow connector ${i+1}`, 'line', xs[i]+255, 318, 38, 0, 'none', '#8DA6B3', 2);
  });
  shape(s, 'Workflow note surface', 'roundRect', 68, 464, 1135, 92, C.pale, '#D3EDE2', 1, 14);
  text(s, 'Workflow note', 'No meter hardware needed', 90, 484, 295, 25, 15, C.darkGreen, true);
  text(s, 'Workflow note body', 'The prototype uses manual inputs and local browser storage. It does not claim to read a utility account or a physical meter automatically', 390, 482, 770, 48, 13, C.ink, false);
  note(s, 'The current PowerGuard prototype supports manual readings and bill usage entry. It stores the resulting information in the browser.');
}

// 3. Usage trend
{
  const s = bodySlide('Sample history makes the trend easy to scan', 'Demonstration monthly values show how PowerGuard presents a household usage pattern');
  const labels = ['Jan','Feb','Mar','Apr','May','Jun'];
  const values = [214,198,226,248,271,259];
  const left = 95, top = 190, plotW = 715, plotH = 330, baseY = top + plotH;
  shape(s, 'Usage chart baseline', 'line', left, baseY, plotW, 0, 'none', '#AFC0C9', 1.2);
  [0,1,2,3].forEach(i => {
    const y = top + i*plotH/3;
    shape(s, `Usage grid ${i}`, 'line', left, y, plotW, 0, 'none', '#E2E9ED', 1);
    text(s, `Usage axis ${i}`, String(300-i*100), left-42, y-9, 34, 18, 9.5, C.muted, false, {align:'right'});
  });
  const max=300, bw=62, gap=46;
  values.forEach((v,i)=>{
    const h=v/max*plotH, x=left+30+i*(bw+gap), y=baseY-h;
    shape(s, `Usage bar ${labels[i]}`, 'roundRect', x, y, bw, h, i===4?C.green:C.blue, 'none', 0, 8);
    text(s, `Usage value ${labels[i]}`, String(v), x, y-26, bw, 20, 11, C.navy, true, {align:'center'});
    text(s, `Usage month ${labels[i]}`, labels[i], x, baseY+10, bw, 20, 10, C.muted, false, {align:'center'});
  });
  panel(s, 866, 193, 326, 139, 'June sample', '259 kWh\n4% below May’s 271 kWh', C.green, 15);
  panel(s, 866, 352, 326, 139, 'How it reads', 'A saved bill period becomes a monthly estimate from kWh per day × 30.', C.blue, 14);
  text(s, 'Usage chart footnote', 'Illustrative demo values from the prototype. They are not readings from a real home.', 95, 568, 780, 20, 10, C.muted, false);
  note(s, 'The chart uses the six sample values shipped in the prototype: Jan 214, Feb 198, Mar 226, Apr 248, May 271, Jun 259 kWh. June is about 4.4% below May, rounded to 4%. These are demonstration values, not measured usage.');
}

// 4. Bill estimate
{
  const s = bodySlide('An editable slab example explains the bill estimate', 'At 186 kWh, the prototype applies configured rates progressively across the sample slabs');
  const rows = [
    ['First 100 kWh', '100 × Rs. 4.50', 'Rs. 450.00', C.green],
    ['Next 86 kWh', '86 × Rs. 6.50', 'Rs. 559.00', C.blue],
    ['Fixed charge', 'Configured amount', 'Rs. 100.00', C.navy2],
  ];
  shape(s, 'Bill calculation surface', 'roundRect', 72, 180, 705, 380, C.white, C.line, 1, 16);
  text(s, 'Bill table heading', 'ILLUSTRATIVE BILL BREAKDOWN', 100, 202, 470, 22, 10, C.muted, true);
  rows.forEach((r,i)=>{
    const y=250+i*78;
    shape(s, `Bill row accent ${i}`, 'roundRect', 101, y+6, 8, 38, r[3], 'none', 0, 4);
    text(s, `Bill row label ${i}`, r[0], 128, y, 205, 44, 14, C.navy, true, {valign:'middle'});
    text(s, `Bill row formula ${i}`, r[1], 354, y, 205, 44, 12, C.muted, false, {valign:'middle'});
    text(s, `Bill row amount ${i}`, r[2], 574, y, 165, 44, 14, C.ink, true, {align:'right',valign:'middle'});
    shape(s, `Bill row divider ${i}`, 'line', 101, y+55, 638, 0, 'none', C.line, 1);
  });
  text(s, 'Bill total label', 'Estimated total', 128, 492, 250, 30, 15, C.navy, true);
  text(s, 'Bill total amount', 'Rs. 1,109.00', 520, 485, 219, 42, 22, C.green, true, {align:'right'});
  panel(s, 823, 182, 369, 151, 'What is included', 'Energy charges from the first two slabs plus the configured fixed charge.', C.green, 14);
  panel(s, 823, 355, 369, 174, 'What may differ', 'Actual state and provider bills can include tariff rules, subsidies, taxes, and other charges that this sample does not model.', C.yellow, 13.5);
  text(s, 'Bill estimate footnote', 'Sample rates: first 100 units at Rs. 4.50, next 100 at Rs. 6.50, above 200 at Rs. 8.50. Rates are editable demo assumptions, not official tariffs.', 76, 578, 1122, 34, 9.5, C.muted, false);
  note(s, 'Calculation: 100 × 4.50 = Rs. 450.00. 86 × 6.50 = Rs. 559.00. Fixed charge = Rs. 100.00. Total = Rs. 1,109.00. The rates and fixed charge are the prototype defaults and must not be presented as an official utility tariff.');
}

// 5. Appliance tracking and what-if
{
  const s = bodySlide('Appliance estimates turn wattage into a simple scenario', 'Users enter rated power, daily hours, and unit count to compare modeled loads');
  shape(s, 'Appliance formula panel', 'roundRect', 70, 181, 501, 354, C.navy, 'none', 0, 18);
  text(s, 'Appliance formula label', 'MONTHLY ENERGY ESTIMATE', 100, 209, 410, 22, 10, '#B8D2DF', true);
  text(s, 'Appliance formula', 'Watts × hours/day × days\n÷ 1,000', 100, 257, 420, 88, 25, C.white, true);
  shape(s, 'Appliance formula divider', 'line', 101, 372, 408, 0, 'none', '#476477', 1);
  text(s, 'Appliance example', '1,200 W AC × 4 h/day × 30 days\n= 144 kWh/month', 101, 398, 410, 66, 16, '#D9E8EF', true);
  text(s, 'Appliance formula note', 'A planning estimate from entered values', 101, 486, 410, 20, 10, '#9FB9C6', false);
  const x1=632, x2=897;
  panel(s, x1, 185, 257, 169, 'Current schedule', '4 hours each day\n144 kWh per 30 days', C.blue, 15);
  panel(s, x2, 185, 295, 169, 'One hour less', '3 hours each day\n108 kWh per 30 days', C.green, 15);
  shape(s, 'Savings comparison surface', 'roundRect', 632, 380, 560, 155, C.pale, '#CDE9DC', 1, 16);
  text(s, 'Savings comparison label', 'MODELED DIFFERENCE', 660, 405, 250, 20, 10, C.darkGreen, true);
  text(s, 'Savings comparison number', '36 kWh', 660, 439, 190, 43, 27, C.green, true);
  text(s, 'Savings comparison explanation', 'per 30 days, before tariff and appliance behavior adjustments', 861, 438, 286, 49, 12, C.ink, false);
  text(s, 'Appliance footnote', 'This scenario is arithmetic, not a guaranteed saving. Cycling, settings, weather, and appliance efficiency affect actual use.', 72, 572, 1120, 24, 9.5, C.muted, false);
  note(s, 'Example uses a 1,200 W appliance at a constant rated draw. Four hours per day for 30 days is 144 kWh. Three hours per day is 108 kWh. The difference is 36 kWh. Actual appliance power varies with conditions and duty cycle.');
}

// 6. Energy detective and coach
{
  const s = bodySlide('The Energy Detective flags changes and leaves the cause open', 'A transparent 20% daily-average threshold prompts a household to check the context');
  shape(s, 'Anomaly left panel', 'roundRect', 72, 190, 486, 351, C.white, C.line, 1, 16);
  text(s, 'Anomaly example heading', 'EXAMPLE PERIOD COMPARISON', 102, 214, 400, 20, 10, C.muted, true);
  text(s, 'Anomaly before', '6.0', 112, 274, 120, 56, 31, C.navy, true, {align:'center'});
  text(s, 'Anomaly before unit', 'kWh/day', 112, 331, 120, 20, 10, C.muted, false, {align:'center'});
  shape(s, 'Anomaly comparison line', 'line', 246, 309, 99, 0, 'none', C.blue, 2);
  text(s, 'Anomaly after', '7.5', 368, 274, 120, 56, 31, C.navy, true, {align:'center'});
  text(s, 'Anomaly after unit', 'kWh/day', 368, 331, 120, 20, 10, C.muted, false, {align:'center'});
  shape(s, 'Anomaly threshold pill', 'roundRect', 110, 399, 374, 72, '#FFF6E6', '#F1E1BE', 1, 14);
  text(s, 'Anomaly threshold result', '+25%  /  review this change', 132, 422, 330, 28, 16, '#8A6423', true, {align:'center'});
  panel(s, 610, 190, 582, 102, 'What it can say', '“Daily usage increased more than 20% versus the prior period.”', C.green, 14);
  panel(s, 610, 316, 582, 102, 'What it can suggest', 'Check billing days, weather, guests, and changes in appliance use.', C.blue, 13.5);
  panel(s, 610, 442, 582, 99, 'What it cannot diagnose', 'It cannot identify a faulty appliance or explain the cause from meter totals alone.', C.yellow, 13.5);
  text(s, 'Anomaly footnote', 'Illustrative example: 7.5 ÷ 6.0 − 1 = 25%. The prototype compares entered periods. It does not use a trained machine learning model.', 72, 574, 1120, 30, 9.5, C.muted, false);
  note(s, 'The app flags a change when the daily average in a new reading period exceeds the prior saved period by more than 20%. This example uses 6.0 and 7.5 kWh/day, a 25% increase. It is a simple heuristic and does not diagnose equipment faults.');
}

// 7. Bill and service connections
{
  const s = bodySlide('Bill upload and utility IDs support a manual workflow', 'The file preview stays local while the user reads units from the bill and adds them to history');
  const cols = [
    {x:72,w:349,n:'1',title:'Choose a bill',body:'Preview a PDF or image in the browser. The prototype does not upload or store the file.'},
    {x:448,w:349,n:'2',title:'Enter the usage',body:'Copy units consumed, billing days, end date, and the matching service connection.'},
    {x:824,w:368,n:'3',title:'Review history',body:'PowerGuard saves the numeric usage entry locally and updates the selected connection view.'},
  ];
  cols.forEach((c,i)=>{
    shape(s, `Bill upload panel ${i}`, 'roundRect', c.x, 210, c.w, 226, C.white, C.line, 1, 16);
    shape(s, `Bill upload number tile ${i}`, 'roundRect', c.x+22, 233, 42, 42, i===1?C.blue:C.green, 'none', 0, 12);
    text(s, `Bill upload step number ${i}`, c.n, c.x+22, 243, 42, 20, 12, C.white, true, {align:'center'});
    text(s, `Bill upload heading ${i}`, c.title, c.x+22, 302, c.w-44, 28, 16, C.navy, true);
    text(s, `Bill upload copy ${i}`, c.body, c.x+22, 346, c.w-44, 65, 12.5, C.ink, false);
  });
  shape(s, 'Account ID note panel', 'roundRect', 72, 466, 1120, 91, C.paleBlue, '#D7E8F5', 1, 14);
  text(s, 'Account ID note', 'TS / AP service IDs organize readings', 96, 487, 380, 22, 14, '#245B86', true);
  text(s, 'Account ID detail', 'A service number or USC ID does not reveal kWh by itself. The prototype does not sign in to utility accounts or fetch private bill data.', 505, 484, 653, 46, 12, C.ink, false);
  text(s, 'Bill upload footnote', 'No OCR is connected. Credentials and OTPs should only go to the utility’s official service.', 74, 578, 1120, 20, 9.5, C.muted, false);
  note(s, 'Current implementation previews a local PDF or image, then asks the user to enter units, billing days, end date, and connection. It does not perform OCR or connect to utility accounts. The service ID alone is not a consumption reading.');
}

// 8. Deployment boundary and next step
{
  const s = bodySlide('A reliable product needs a secure data path', 'The current prototype demonstrates household analysis. Production use needs verified integrations');
  shape(s, 'Prototype scope panel', 'roundRect', 72, 184, 527, 373, C.white, C.line, 1, 16);
  pill(s, 'WORKING IN BROWSER', 99, 207, 164, C.pale, C.darkGreen);
  const left = [
    'Manual readings and bill usage entry',
    'Editable tariff assumptions and estimates',
    'Appliance load and what-if calculations',
    'Local history, alerts, and CSV export',
  ];
  left.forEach((v,i)=>{
    shape(s, `Prototype status dot ${i}`, 'ellipse', 104, 268+i*55, 11, 11, C.green, 'none', 0);
    text(s, `Prototype status ${i}`, v, 127, 262+i*55, 426, 27, 12.5, C.ink, false);
  });
  shape(s, 'Production needs panel', 'roundRect', 632, 184, 560, 373, C.navy, 'none', 0, 16);
  pill(s, 'BEFORE REAL-WORLD DEPLOYMENT', 660, 207, 237, '#26465A', '#CFE1E9');
  const right = [
    'Utility data access with consent and provider approval',
    'Secure identity, storage, and deletion controls',
    'Validated tariffs and bill-document extraction',
    'Measured AI evaluation and clear failure handling',
  ];
  right.forEach((v,i)=>{
    shape(s, `Deployment status dot ${i}`, 'ellipse', 666, 268+i*55, 11, 11, C.lime, 'none', 0);
    text(s, `Deployment status ${i}`, v, 689, 261+i*55, 455, 36, 12, C.white, false);
  });
  text(s, 'Scope close', 'PowerGuard presents estimates with their assumptions. It does not represent them as live utility readings.', 73, 584, 1114, 32, 13, C.navy, true);
  note(s, 'The prototype stores household inputs in browser local storage. It has no secure account service, provider API, live meter feed, OCR pipeline, real community dataset, or trained ML model.');
}

await fs.mkdir(build, { recursive: true });
for (const [index, slide] of p.slides.items.entries()) {
  const blob = await p.export({ slide, format: 'png', scale: 1 });
  await fs.writeFile(path.join(build, `slide-${String(index+1).padStart(2,'0')}.png`), new Uint8Array(await blob.arrayBuffer()));
}
const draft = await PresentationFile.exportPptx(p);
await draft.save(path.join(build, 'powerguard_ai_overview-draft.pptx'));
console.log(JSON.stringify({ slideCount: p.slides.items.length, font, build }));
