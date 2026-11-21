(function () {
'use strict';
// ------------------------------------------------------------------ state
const S = {
  readings: [],   // {t: Date, mg, tag, note, approx}
  foods: [],      // {t: Date, name, qty, size, kcal, carbs, fiber, sugars, protein, fat}
  meals: [],      // {t, items, carbs, fiber, sugars, protein, fat, kcal, net, label}
  bgSample: true, foodSample: true,
  threshold: 180, windowMin: 180, span: 0, viewEnd: null, focus: null,
};
const MINUTE = 60000, HOUR = 3600000, DAY = 86400000;
const $ = (id) => document.getElementById(id);
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt1 = (n) => (Math.round(n * 10) / 10).toString();
const fmtTime = (d) => d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
const fmtDay = (d) => d.toLocaleDateString([], { weekday: 'short', month: 'short', day: 'numeric' });
const fmtDT = (d) => fmtDay(d) + ', ' + fmtTime(d);
const fmtAgo = (ms) => { const m = Math.round(ms / MINUTE); const h = Math.floor(m / 60); return (h ? h + 'h ' : '') + (m % 60) + 'm'; };
const store = { get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, set(k, v) { try { localStorage.setItem(k, v); } catch (e) {} } };

// ------------------------------------------------------------------ parsing helpers
const MONTHS = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11,
  january: 0, february: 1, march: 2, april: 3, june: 5, july: 6, august: 7, september: 8, october: 9, november: 10, december: 11 };

function parseCSV(text) {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const first = text.split(/\r?\n/, 1)[0] || '';
  const delim = (first.match(/;/g) || []).length > (first.match(/,/g) || []).length ? ';' : ',';
  const rows = []; let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; }
      else cell += c;
    } else if (c === '"') q = true;
    else if (c === delim) { row.push(cell); cell = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += c;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((c) => c.trim() !== ''));
}

function parseDate(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  if (typeof v === 'number') { const d = new Date(Math.round((v - 25569) * DAY)); return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()); }
  const s = String(v || '').trim(); let m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return new Date(+m[1], +m[2] - 1, +m[3]);
  if ((m = s.match(/^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})/)) && MONTHS[m[1].toLowerCase()] != null) return new Date(+m[3], MONTHS[m[1].toLowerCase()], +m[2]);
  if ((m = s.match(/^(\d{1,2})\s+([A-Za-z]{3,9})\.?\s+(\d{4})/)) && MONTHS[m[2].toLowerCase()] != null) return new Date(+m[3], MONTHS[m[2].toLowerCase()], +m[1]);
  if ((m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/))) return new Date(+m[3], +m[2] - 1, +m[1]);
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/))) { const y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; return new Date(y, +m[1] - 1, +m[2]); }
  const d = new Date(s); return isNaN(d) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate());
}
function parseTimeMinutes(v) {
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  if (typeof v === 'number') return Math.round((v % 1) * 1440);
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?/);
  if (!m) return null;
  let h = +m[1]; const ap = m[3] && m[3].toLowerCase();
  if (ap === 'pm' && h < 12) h += 12; if (ap === 'am' && h === 12) h = 0;
  return h * 60 + +m[2];
}
const at = (date, mins) => new Date(date.getFullYear(), date.getMonth(), date.getDate(), 0, mins);
const findCol = (header, ...res) => { for (const re of res) { const i = header.findIndex((h) => re.test(String(h || ''))); if (i >= 0) return i; } return -1; };
const toNum = (v) => { if (v == null || v === '') return 0; const n = typeof v === 'number' ? v : parseFloat(String(v).replace(',', '.')); return isFinite(n) ? n : 0; };

// ---- mySugr CSV
// Any table (mySugr CSV, or an Excel/CSV of your own) with a date column and a glucose column.
function readGlucoseTable(rows) {
  const G = [/blood\s*(glucose|sugar)/i, /glucose/i, /^bg\b/i, /^reading/i, /mg\/dl/i, /mmol/i];
  const hi = rows.findIndex((r) => { const h = r.map(cellStr); return findCol(h, /date/i, /^day$/i) >= 0 && findCol(h, ...G) >= 0; });
  if (hi < 0) throw new Error('Could not find a date column and a blood glucose column.');
  const h = rows[hi].map(cellStr);
  const iD = findCol(h, /^date$/i, /^date\b/i, /date/i, /^day$/i), iT = findCol(h, /^time$/i, /^time\b/i);
  const iG = findCol(h, ...G);
  const iTag = findCol(h, /^tags?$/i, /tag/i, /^meal$/i, /^context$/i), iN = findCol(h, /^notes?$/i, /note/i, /comment/i);
  const unitMmol = /mmol/i.test(h[iG]);
  const out = [];
  for (const r of rows.slice(hi + 1)) {
    let g = toNum(r[iG]); if (!g) continue;
    const d = parseDate(r[iD]); if (!d) continue;
    let mins = iT >= 0 ? parseTimeMinutes(r[iT]) : null;
    if (mins == null) { // a combined date-time cell
      const v = r[iD];
      if (v instanceof Date && (v.getHours() || v.getMinutes())) mins = v.getHours() * 60 + v.getMinutes();
      else if (typeof v === 'number' && v % 1) mins = Math.round((v % 1) * 1440);
      else { const m = cellStr(v).match(/(\d{1,2}:\d{2}(?::\d{2})?\s*(?:[AaPp][Mm])?)\s*$/); if (m) mins = parseTimeMinutes(m[1]); }
    }
    const mmol = unitMmol || g < 35; // values under 35 are mmol/L
    out.push({ t: at(d, mins == null ? 720 : mins), mg: Math.round(mmol ? g * 18.016 : g), tag: iTag >= 0 ? cellStr(r[iTag]) : '', note: iN >= 0 ? cellStr(r[iN]) : '', approx: mins == null });
  }
  if (!out.length) throw new Error('No blood glucose readings were found.');
  return out;
}
const parseMySugrCSV = (text) => readGlucoseTable(parseCSV(text));

// ---- mySugr PDF report (reads readings off the daily hourly grid; times are approximate)
let pdfLoading = null;
function loadScript(src) { return new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => rej(new Error('Could not load the PDF reader.')); document.head.appendChild(s); }); }
function loadPdfJs() {
  if (!pdfLoading) {
    const base = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/';
    pdfLoading = loadScript(base + 'pdf.min.js').then(() => loadScript(base + 'pdf.worker.min.js')).then(() => {
      const lib = window.pdfjsLib; lib.GlobalWorkerOptions.workerSrc = base + 'pdf.worker.min.js'; return lib;
    });
  }
  return pdfLoading;
}
async function parseMySugrPDF(buf) {
  const lib = await loadPdfJs();
  const doc = await lib.getDocument({ data: buf, disableWorker: true, isEvalSupported: false }).promise;
  const DAYRE = /^(SUN|MON|TUE|WED|THU|FRI|SAT),\s*(\d{1,2})\.?$/;
  const WEEKRE = /^(?:Sun|Mon|Tue|Wed|Thu|Fri|Sat)\s+([A-Za-z]+)\s+(\d{1,2})\s+(\d{4})\s*-/;
  const HOURRE = /^(\d{1,2}):00\s*(AM|PM)$/i;
  const out = []; let cursor = null; let hourFit = null; let carryDay = null;
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const items = (await page.getTextContent()).items.filter((it) => it.str && it.str.trim()).map((it) => ({
      s: it.str.trim(), x: it.transform[4], y: it.transform[5], w: it.width, h: it.height }));
    // week header sets the date cursor
    const week = items.find((it) => WEEKRE.test(it.s));
    if (week) { const m = week.s.match(WEEKRE); const mo = MONTHS[m[1].toLowerCase()]; if (mo != null) cursor = new Date(+m[3], mo, +m[2] - 1); }
    // day headers on this page, top to bottom
    const days = [];
    for (const it of items.filter((i) => DAYRE.test(i.s)).sort((a, b) => b.y - a.y)) {
      const n = +it.s.match(DAYRE)[2];
      if (cursor) { let c = new Date(cursor); for (let k = 0; k < 8; k++) { c = new Date(c.getFullYear(), c.getMonth(), c.getDate() + 1); if (c.getDate() === n) break; } cursor = c; }
      const labels = items.filter((i) => Math.abs(i.y - it.y) < 4 && HOURRE.test(i.s)).map((i) => { const m = i.s.match(HOURRE); let hr = +m[1] % 12; if (/pm/i.test(m[2])) hr += 12; return { hr, x: i.x + i.w / 2 }; });
      if (labels.length >= 2) { // least squares hour = a*x + b
        const n2 = labels.length, sx = labels.reduce((a, l) => a + l.x, 0), sy = labels.reduce((a, l) => a + l.hr, 0);
        const sxx = labels.reduce((a, l) => a + l.x * l.x, 0), sxy = labels.reduce((a, l) => a + l.x * l.hr, 0);
        const a = (n2 * sxy - sx * sy) / (n2 * sxx - sx * sx); hourFit = { a, b: (sy - a * sx) / n2 };
      }
      days.push({ y: it.y, date: cursor ? new Date(cursor) : null, fit: hourFit });
    }
    const dayFor = (y) => { let best = null; for (const d of days) if (d.y > y && (!best || d.y < best.y)) best = d; return best || carryDay; };
    // footnote legends: small digit followed by text, below a day's rows
    const marks = items.filter((i) => /^\d$/.test(i.s) && i.h < 6.2 && i.h > 4.5);
    const legend = new Map(); // dayDate|digit -> text
    for (const mk of marks) {
      const d = dayFor(mk.y); if (!d || !d.date) continue;
      const line = items.filter((i) => Math.abs(i.y - (mk.y - 2)) < 3 && i.x > mk.x && i.x < 560 && !(i.h < 6.2 && /^\d$/.test(i.s))).sort((a, b) => a.x - b.x);
      const nextMark = marks.filter((o) => o !== mk && Math.abs(o.y - mk.y) < 2 && o.x > mk.x).sort((a, b) => a.x - b.x)[0];
      const words = line.filter((i) => !nextMark || i.x < nextMark.x).map((i) => i.s);
      legend.set(d.date.toDateString() + '|' + mk.s, words.join(' ').replace(/\s+,/g, ',').trim());
    }
    // blood sugar rows
    for (const row of items.filter((i) => /^Blood sugar$/i.test(i.s))) {
      const d = dayFor(row.y); if (!d || !d.date || !d.fit) continue;
      const vals = items.filter((i) => Math.abs(i.y - row.y) < 2.5 && i.x > row.x + row.w && /^\d{2,3}$/.test(i.s) && i.x < 520);
      for (const v of vals) {
        const sup = items.find((i) => /^\d$/.test(i.s) && i.h < v.h * 0.75 && Math.abs(i.x - (v.x + v.w)) < 3 && i.y > v.y);
        const note = sup ? legend.get(d.date.toDateString() + '|' + sup.s) || '' : '';
        const hr = d.fit.a * (v.x + v.w / 2) + d.fit.b;
        const mins = Math.max(0, Math.min(1439, Math.round(hr * 4) * 15));
        const tagM = note.match(/(Before meal|After meal|Bedtime|Fasting|Breakfast|Lunch|Dinner)/i);
        out.push({ t: at(d.date, mins), mg: +v.s, tag: tagM ? tagM[1] : '', note: note.replace(/^\/\s*/, ''), approx: true });
      }
    }
    if (days.length) carryDay = days.reduce((a, b) => (a.y < b.y ? a : b));
  }
  if (!out.length) throw new Error('No blood sugar readings were found in this PDF.');
  return out.sort((a, b) => a.t - b.t);
}

// ---- Food logs: MacroFactor, Cronometer, MyFitnessPal, Lose It!, or any Excel/CSV with date + carbs columns
// Apps that log by meal slot instead of time get these estimated times.
const SLOT_TIMES = { breakfast: 8 * 60, lunch: 12 * 60 + 30, dinner: 18 * 60 + 30, supper: 18 * 60 + 30, snack: 15 * 60 + 30, snacks: 15 * 60 + 30 };
const FOOD_COLS = {
  d: [/^date$/i, /^day$/i, /^date\b/i], t: [/^time$/i, /^time\b/i], n: [/^food name$/i, /^name$/i, /^food$/i, /^description$/i, /^item$/i, /food name/i],
  slot: [/^meal$/i, /^group$/i, /^type$/i, /^meal type$/i, /^meal name$/i], qty: [/^serving qty/i, /^quantity$/i, /^amount$/i, /^servings?$/i],
  kcal: [/^calories/i, /^energy/i, /^kcal/i],
  carbs: [/^carbs( \(g\))?$/i, /^carbohydrates?( \(g\))?$/i, /^total carb/i, /^carb(s|ohydrate)/i], net: [/^net carbs/i],
  fiber: [/^fib(er|re)/i, /dietary fib/i], sugars: [/^sugars?( \(g\))?$/i, /^total sugars?/i],
  protein: [/^protein/i], fat: [/^fat( \(g\))?$/i, /^total fat/i, /^fat\b/i],
};
const FOOD_APPS = [ // [app name, header test on lower-case headers]
  ['MacroFactor', (h) => h.includes('food name') && h.includes('serving qty')],
  ['Cronometer', (h) => h.includes('day') && h.includes('group') && h.some((x) => /^energy/.test(x))],
  ['MyFitnessPal', (h) => h.includes('meal') && h.includes('carbohydrates (g)') && !h.some((x) => /^(name|food name|food)$/.test(x))],
  ['Lose It!', (h) => h.includes('name') && h.includes('type') && h.includes('units')],
];
const cellStr = (c) => String(c == null ? '' : c).trim();
function readFoodTable(rows) {
  const hi = rows.findIndex((r) => { const h = r.map(cellStr); return findCol(h, ...FOOD_COLS.d) >= 0 && (findCol(h, ...FOOD_COLS.carbs) >= 0 || findCol(h, ...FOOD_COLS.net) >= 0); });
  if (hi < 0) throw new Error('Could not find a date column and a carbs column. Export the food log (not a summary) from your food app.');
  const h = rows[hi].map(cellStr), lower = h.map((x) => x.toLowerCase());
  const app = (FOOD_APPS.find(([, test]) => test(lower)) || ['Food log'])[0];
  const c = {}; for (const k in FOOD_COLS) c[k] = findCol(h, ...FOOD_COLS[k]);
  if (c.carbs >= 0 && /net/i.test(h[c.carbs])) c.carbs = -1;
  const out = []; let slotTimed = 0, unnamed = 0;
  for (const r of rows.slice(hi + 1)) {
    const d = parseDate(r[c.d]); if (!d) continue;
    const slot = c.slot >= 0 ? cellStr(r[c.slot]) : '';
    let mins = c.t >= 0 ? parseTimeMinutes(r[c.t]) : null;
    if (mins == null && c.d >= 0 && r[c.d] instanceof Date && (r[c.d].getHours() || r[c.d].getMinutes())) mins = r[c.d].getHours() * 60 + r[c.d].getMinutes();
    const approx = mins == null;
    if (approx) { const k = slot.toLowerCase().replace(/[^a-z]/g, ''); mins = SLOT_TIMES[k] != null ? SLOT_TIMES[k] : 12 * 60; slotTimed++; }
    let name = c.n >= 0 ? cellStr(r[c.n]) : '';
    if (!name) { name = (slot || 'Meal') + ' (meal total)'; unnamed++; }
    const fiber = c.fiber >= 0 ? toNum(r[c.fiber]) : 0;
    const carbs = c.carbs >= 0 ? toNum(r[c.carbs]) : c.net >= 0 ? toNum(r[c.net]) + fiber : 0;
    const kcal = c.kcal >= 0 ? toNum(r[c.kcal]) : 0;
    if (!carbs && !kcal) continue;
    out.push({ t: at(d, mins), name, slot, qty: c.qty >= 0 ? toNum(r[c.qty]) : 1, kcal, carbs, fiber,
      sugars: c.sugars >= 0 ? toNum(r[c.sugars]) : 0, protein: c.protein >= 0 ? toNum(r[c.protein]) : 0, fat: c.fat >= 0 ? toNum(r[c.fat]) : 0, approx });
  }
  if (!out.length) throw new Error('No food entries were found.');
  return { foods: out, app, slotTimed: slotTimed > 0, mealTotals: unnamed === out.length };
}
// ---- spreadsheets (Excel or CSV): rows of cells, sheet by sheet
function sheetsOf(name, data) {
  if (/\.(csv|txt|tsv)$/i.test(name)) return [parseCSV(data)];
  const wb = XLSX.read(new Uint8Array(data), { type: 'array', cellDates: true }); // SheetJS needs bytes, not an ArrayBuffer
  // sheets with "food" in the name first (MacroFactor's Food Log), so daily-total sheets are used only as a fallback
  const names = [...wb.SheetNames].sort((a, b) => (/food/i.test(b) ? 1 : 0) - (/food/i.test(a) ? 1 : 0));
  return names.map((n) => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }));
}
function firstThatReads(sheets, reader) {
  let err = null;
  for (const s of sheets) { try { return reader(s); } catch (e) { err = e; } }
  throw err || new Error('The file is empty.');
}
const isTextName = (n) => /\.(csv|txt|tsv)$/i.test(n);

// ------------------------------------------------------------------ analysis
function buildMeals(foods) {
  const sorted = [...foods].sort((a, b) => a.t - b.t); const meals = [];
  for (const f of sorted) {
    const last = meals[meals.length - 1];
    if (last && f.t - last.end <= 20 * MINUTE) { last.items.push(f); last.end = f.t; }
    else meals.push({ t: f.t, end: f.t, items: [f] });
  }
  for (const m of meals) {
    for (const k of ['carbs', 'fiber', 'sugars', 'protein', 'fat', 'kcal']) m[k] = m.items.reduce((a, f) => a + f[k], 0);
    m.net = Math.max(0, m.carbs - m.fiber);
    const h = m.t.getHours() + m.t.getMinutes() / 60;
    m.label = h >= 4 && h < 10.5 ? 'Breakfast' : h >= 10.5 && h < 15 ? 'Lunch' : h >= 17 && h < 21 ? 'Dinner' : 'Snack';
  }
  return meals;
}
function mealsBefore(r) {
  const lo = r.t - S.windowMin * MINUTE, hi = r.t - 15 * MINUTE;
  return S.meals.filter((m) => m.t >= lo && m.t <= hi).sort((a, b) => b.t - a.t);
}
function analyse() {
  const thr = S.threshold;
  for (const r of S.readings) {
    r.meals = mealsBefore(r);
    r.high = r.mg > thr;
    // a reading taken before the meal (within 90 min) gives the rise
    const m0 = r.meals[r.meals.length - 1];
    r.before = m0 ? S.readings.filter((o) => o.t <= m0.t && m0.t - o.t <= 90 * MINUTE).sort((a, b) => b.t - a.t)[0] : null;
  }
  S.spikes = S.readings.filter((r) => r.high).sort((a, b) => b.t - a.t);
  // food ranking over readings that have food before them
  const map = new Map();
  for (const r of S.readings) {
    if (!r.meals.length) continue;
    const seen = new Set();
    for (const m of r.meals) for (const f of m.items) {
      if (seen.has(f.name)) continue; seen.add(f.name);
      const e = map.get(f.name) || { name: f.name, n: 0, spikes: 0, sum: 0, carbs: 0 };
      e.n++; e.sum += r.mg; e.carbs += f.carbs; if (r.high) e.spikes++; map.set(f.name, e);
    }
  }
  S.foodStats = [...map.values()].map((e) => ({ ...e, avg: e.sum / e.n, avgCarbs: e.carbs / e.n, rate: e.spikes / e.n }))
    .sort((a, b) => b.spikes - a.spikes || b.rate - a.rate || b.avg - a.avg);
}

// ------------------------------------------------------------------ rendering: shared
function foodsListHTML(meals, ref) {
  if (!meals.length) return '<div class="none">No food logged in the ' + (S.windowMin / 60) + ' hours before this reading.</div>';
  return meals.map((m) => '<div><div class="sub">' + esc(m.label) + ' · ' + esc(fmtTime(m.t)) + (ref ? ' · ' + esc(fmtAgo(ref - m.t)) + ' before' : '') + '</div><ul>' +
    m.items.map((f) => '<li><span>' + esc(f.name) + '</span><span class="q">' + esc(fmt1(f.carbs)) + 'g carbs</span></li>').join('') + '</ul></div>').join('');
}
function totalsLine(meals) {
  const t = meals.reduce((a, m) => ({ net: a.net + m.net, sugars: a.sugars + m.sugars, fiber: a.fiber + m.fiber, kcal: a.kcal + m.kcal }), { net: 0, sugars: 0, fiber: 0, kcal: 0 });
  return 'Net carbs ' + Math.round(t.net) + 'g · sugars ' + Math.round(t.sugars) + 'g · fiber ' + Math.round(t.fiber) + 'g · ' + Math.round(t.kcal) + ' kcal';
}
function readingTipHTML(r) {
  return '<div class="hd"><span class="val' + (r.high ? ' high' : '') + '">' + r.mg + ' <small class="sub">mg/dL</small></span><span class="sub">' + esc(fmtDT(r.t)) + (r.approx ? ' (approx.)' : '') + '</span></div>' +
    (r.tag || r.note ? '<div class="sub">' + esc([r.tag, r.note].filter(Boolean).join(' · ')) + '</div>' : '') +
    (r.high ? '<div><strong>Eaten before this spike</strong></div>' : '<div class="sub">Eaten before</div>') +
    foodsListHTML(r.meals, r.t) + (r.meals.length ? '<div class="tot">' + esc(totalsLine(r.meals)) + (r.before ? ' · rose ' + (r.mg - r.before.mg) + ' from ' + r.before.mg : '') + '</div>' : '');
}
function mealTipHTML(m) {
  const after = S.readings.filter((r) => r.meals.includes(m)).sort((a, b) => a.t - b.t);
  return '<div class="hd"><strong>' + esc(m.label) + '</strong><span class="sub">' + esc(fmtDT(m.t)) + '</span></div><ul>' +
    m.items.map((f) => '<li><span>' + esc(f.name) + '</span><span class="q">' + esc(fmt1(f.carbs)) + 'g</span></li>').join('') + '</ul>' +
    '<div class="tot">' + esc(totalsLine([m])) + '</div>' +
    (after.length ? '<div class="sub">Reading after: ' + after.map((r) => esc(r.mg + ' at ' + fmtTime(r.t))).join(', ') + '</div>' : '<div class="sub">No reading in the ' + (S.windowMin / 60) + ' hours after.</div>');
}

// ------------------------------------------------------------------ tooltip
let tipEl = null, pinned = false;
function showTip(container, html, x, y, pin) {
  hideTip(true);
  tipEl = document.createElement('div'); tipEl.className = 'tip' + (pin ? ' pinned' : ''); tipEl.innerHTML = html; container.appendChild(tipEl);
  pinned = !!pin;
  const cw = container.clientWidth, ch = container.clientHeight || 300, tw = tipEl.offsetWidth, th = tipEl.offsetHeight;
  // open to the side away from the nearer edge, clear of the circle (GAP is larger than the dot's radius)
  const GAP = 18;
  let left = x > cw / 2 ? x - tw - GAP : x + GAP;
  left = Math.max(4, Math.min(left, cw - tw - 4));
  // near the top: hang down from the point; near the bottom: rise up from it; otherwise centre on it
  let top = y < ch * 0.35 ? y - 12 : y > ch * 0.65 ? y - th + 12 : y - th / 2;
  top = Math.max(4, Math.min(top, ch - th - 4));
  tipEl.style.left = left + 'px'; tipEl.style.top = top + 'px';
  if (!matchMedia('(prefers-reduced-motion: reduce)').matches) {
    if (window.gsap) window.gsap.fromTo(tipEl, { opacity: 0 }, { opacity: 1, duration: 0.2, ease: 'power1.out', overwrite: true });
    else tipEl.classList.add('fx');
  }
}
function hideTip(force) { if (tipEl && (force || !pinned)) { tipEl.remove(); tipEl = null; pinned = false; } }
document.addEventListener('click', (e) => { if (pinned && !e.target.closest('.tip') && !e.target.closest('[data-hit]')) hideTip(true); });

// ------------------------------------------------------------------ timeline
const NS = 'http://www.w3.org/2000/svg';
const el = (name, attrs, parent) => { const n = document.createElementNS(NS, name); for (const k in attrs) n.setAttribute(k, attrs[k]); if (parent) parent.appendChild(n); return n; };
function extent() {
  const ts = [...S.readings.map((r) => +r.t), ...S.meals.map((m) => +m.t)];
  if (!ts.length) return null;
  const lo = new Date(Math.min(...ts)), hi = new Date(Math.max(...ts));
  return [new Date(lo.getFullYear(), lo.getMonth(), lo.getDate()), new Date(hi.getFullYear(), hi.getMonth(), hi.getDate() + 1)];
}
function viewRange() {
  const ex = extent(); if (!ex) return null;
  if (!S.span) return ex;
  let end = S.viewEnd || ex[1];
  if (end > ex[1]) end = ex[1];
  let start = new Date(end - S.span * DAY);
  if (start < ex[0]) { start = ex[0]; end = new Date(+start + S.span * DAY); }
  return [start, end];
}
function drawTimeline() {
  const box = $('chart'); box.innerHTML = ''; tipEl = null; pinned = false;
  const vr = viewRange(); if (!vr) { box.textContent = 'No data to show.'; return; }
  const [t0, t1] = vr; const ex = extent();
  $('prev').disabled = !S.span || t0 <= ex[0]; $('next').disabled = !S.span || t1 >= ex[1];
  $('rangeLabel').textContent = fmtDay(t0) + ' – ' + fmtDay(new Date(t1 - 1));
  const W = Math.max(box.clientWidth, 260), narrow = W < 560;
  const H = Math.max(260, box.clientHeight || (narrow ? 300 : 340)), ml = 40, mr = 10, mt = 12, mealH = 56, gap = 22, axisH = 26;
  const plotB = H - axisH - mealH - gap; // bottom of glucose plot
  const vals = S.readings.map((r) => r.mg);
  const yMax = Math.max(250, Math.ceil((Math.max(...vals, S.threshold) + 20) / 50) * 50), yMin = 50;
  const x = (t) => ml + ((t - t0) / (t1 - t0)) * (W - ml - mr);
  const y = (v) => mt + (1 - (v - yMin) / (yMax - yMin)) * (plotB - mt);
  const svg = el('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': 'Blood sugar readings and meals over time' }, box);
  // target band + grid
  el('rect', { x: ml, y: y(180), width: W - ml - mr, height: y(70) - y(180), fill: 'var(--band)' }, svg);
  for (let v = 100; v <= yMax; v += 50) {
    el('line', { x1: ml, x2: W - mr, y1: y(v), y2: y(v), stroke: 'var(--line)', 'stroke-width': 1 }, svg);
    const tx = el('text', { x: ml - 6, y: y(v) + 4, 'text-anchor': 'end', fill: 'var(--ink-3)', 'font-size': 11, 'font-family': 'var(--font-num)' }, svg); tx.textContent = v;
  }
  el('line', { x1: ml, x2: W - mr, y1: y(S.threshold), y2: y(S.threshold), stroke: 'var(--high)', 'stroke-width': 1.5, 'stroke-dasharray': '5 4' }, svg);
  const thl = el('text', { x: W - mr, y: y(S.threshold) - 5, 'text-anchor': 'end', fill: 'var(--high)', 'font-size': 11, 'font-weight': 600 }, svg); thl.textContent = 'Spike line ' + S.threshold;
  // day grid + labels
  const days = Math.round((t1 - t0) / DAY); const every = days > 14 ? (narrow ? 4 : 2) : days > 7 ? (narrow ? 2 : 1) : 1;
  for (let i = 0; i <= days; i++) {
    const d = new Date(t0.getFullYear(), t0.getMonth(), t0.getDate() + i), xx = x(d);
    el('line', { x1: xx, x2: xx, y1: mt, y2: H - axisH, stroke: 'var(--line)', 'stroke-width': i % every === 0 ? 1 : 0.5, opacity: i % every === 0 ? 1 : 0.5 }, svg);
    if (i < days && i % every === 0) {
      const lab = el('text', { x: xx + 4, y: H - 8, fill: 'var(--ink-2)', 'font-size': 11 }, svg);
      lab.textContent = days <= 7 ? d.toLocaleDateString([], { weekday: 'short', day: 'numeric' }) : d.toLocaleDateString([], { month: 'short', day: 'numeric' });
    }
  }
  // meal lane
  const laneTop = plotB + gap, laneB = H - axisH - 4;
  const maxNet = Math.max(60, ...S.meals.map((m) => m.net));
  const lt = el('text', { x: ml - 6, y: laneTop + 10, 'text-anchor': 'end', fill: 'var(--ink-3)', 'font-size': 10 }, svg); lt.textContent = 'Meals';
  const visibleMeals = S.meals.filter((m) => m.t >= t0 && m.t <= t1);
  const bw = Math.max(3, Math.min(8, (W - ml - mr) / ((t1 - t0) / HOUR) * 0.9));
  // links from spike to the meals before it
  const linkG = el('g', {}, svg);
  for (const r of S.readings) {
    if (!r.high || r.t < t0 || r.t > t1) continue;
    for (const m of r.meals) el('path', { d: 'M' + x(m.t) + ' ' + laneTop + ' L' + x(r.t) + ' ' + y(r.mg), stroke: 'var(--high)', 'stroke-width': 1, 'stroke-dasharray': '2 3', fill: 'none', opacity: 0.6 }, linkG);
  }
  for (const m of visibleMeals) {
    const h = Math.max(3, (m.net / maxNet) * (laneB - laneTop)), xx = x(m.t);
    const linked = S.spikes.some((r) => r.meals.includes(m));
    el('rect', { x: xx - bw / 2, y: laneB - h, width: bw, height: h, rx: Math.min(2, bw / 2), fill: 'var(--meal)', opacity: linked ? 1 : 0.55 }, svg);
    const hit = el('rect', { x: xx - Math.max(bw, 14) / 2, y: laneTop - 4, width: Math.max(bw, 14), height: laneB - laneTop + 8, fill: 'transparent', 'data-hit': 1, style: 'cursor:pointer' }, svg);
    bindTip(hit, () => mealTipHTML(m), () => [xx, laneTop]);
  }
  // readings
  const pts = S.readings.filter((r) => r.t >= t0 && r.t <= t1);
  for (const r of pts) {
    const cx = x(r.t), cy = y(r.mg);
    if (S.focus === r) el('circle', { cx, cy, r: 7, fill: 'none', stroke: 'var(--high)', 'stroke-width': 2, class: 'pulse' }, svg);
    el('circle', { cx, cy, r: r.high ? 6 : 4.5, fill: r.high ? 'var(--high)' : 'var(--accent)', stroke: 'var(--surface)', 'stroke-width': 2 }, svg);
    if (r.high && (S.span || pts.filter((p) => p.high).length <= 14)) {
      const lb = el('text', { x: cx, y: cy - 10, 'text-anchor': 'middle', fill: 'var(--ink)', 'font-size': 11, 'font-family': 'var(--font-num)', 'font-weight': 500 }, svg); lb.textContent = r.mg;
    }
    const hit = el('circle', { cx, cy, r: 13, fill: 'transparent', 'data-hit': 1, style: 'cursor:pointer', tabindex: 0, 'aria-label': r.mg + ' mg/dL at ' + fmtDT(r.t) }, svg);
    bindTip(hit, () => readingTipHTML(r), () => [cx, cy]);
  }
  if (S.focus && S.focus.t >= t0 && S.focus.t <= t1) {
    const f = S.focus; requestAnimationFrame(() => showTip(box, readingTipHTML(f), x(f.t) * box.clientWidth / W, y(f.mg), true));
  }
}
function bindTip(node, html, pos) {
  const box = node.closest('.chart');
  const scale = () => box.clientWidth / Math.max(box.clientWidth, 300);
  const show = (pin) => { const [px, py] = pos(); showTip(box, html(), px * scale(), py, pin); };
  node.addEventListener('mouseenter', () => { if (!pinned) show(false); });
  node.addEventListener('mouseleave', () => hideTip(false));
  node.addEventListener('focus', () => show(false));
  node.addEventListener('blur', () => hideTip(false));
  node.addEventListener('click', (e) => { e.stopPropagation(); show(true); });
}

// ------------------------------------------------------------------ scatter: net carbs before vs reading
function drawScatter() {
  const box = $('scatter'); box.innerHTML = '';
  const pts = S.readings.filter((r) => r.meals.length);
  if (!pts.length) { box.innerHTML = '<p class="muted">No readings have food logged before them yet.</p>'; return; }
  const W = Math.max(box.clientWidth, 260), H = Math.max(200, box.clientHeight || 240), ml = 40, mr = 10, mt = 10, mb = 34;
  const net = (r) => r.meals.reduce((a, m) => a + m.net, 0);
  const xMax = Math.ceil(Math.max(...pts.map(net), 40) / 20) * 20, yMax = Math.max(250, Math.ceil((Math.max(...pts.map((r) => r.mg)) + 10) / 50) * 50), yMin = 50;
  const x = (v) => ml + (v / xMax) * (W - ml - mr), y = (v) => mt + (1 - (v - yMin) / (yMax - yMin)) * (H - mt - mb);
  const svg = el('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': 'Net carbs eaten before each reading compared with the reading' }, box);
  // dark grey plot background, drawn first so the green target band sits on top of it
  el('rect', { x: ml, y: mt, width: W - ml - mr, height: H - mt - mb, fill: 'var(--surface-2)' }, svg);
  el('rect', { x: ml, y: y(180), width: W - ml - mr, height: y(70) - y(180), fill: 'var(--band)' }, svg);
  for (let v = 100; v <= yMax; v += 50) { el('line', { x1: ml, x2: W - mr, y1: y(v), y2: y(v), stroke: 'var(--line)' }, svg); const t = el('text', { x: ml - 6, y: y(v) + 4, 'text-anchor': 'end', fill: 'var(--ink-3)', 'font-size': 11, 'font-family': 'var(--font-num)' }, svg); t.textContent = v; }
  const step = xMax > 120 ? 40 : 20;
  for (let v = 0; v <= xMax; v += step) { const t = el('text', { x: x(v), y: H - mb + 16, 'text-anchor': 'middle', fill: 'var(--ink-3)', 'font-size': 11, 'font-family': 'var(--font-num)' }, svg); t.textContent = v; }
  const xl = el('text', { x: (ml + W - mr) / 2, y: H - 4, 'text-anchor': 'middle', fill: 'var(--ink-2)', 'font-size': 11 }, svg); xl.textContent = 'Net carbs eaten before (g)';
  el('line', { x1: ml, x2: W - mr, y1: y(S.threshold), y2: y(S.threshold), stroke: 'var(--high)', 'stroke-dasharray': '5 4', 'stroke-width': 1.5 }, svg);
  for (const r of pts) {
    const cx = x(net(r)), cy = y(r.mg);
    el('circle', { cx, cy, r: 5, fill: r.high ? 'var(--high)' : 'var(--accent)', stroke: 'var(--surface)', 'stroke-width': 2, opacity: 0.9 }, svg);
    const hit = el('circle', { cx, cy, r: 11, fill: 'transparent', 'data-hit': 1, style: 'cursor:pointer' }, svg);
    bindTip(hit, () => readingTipHTML(r), () => [cx, cy]);
  }
}

// ------------------------------------------------------------------ lists, tiles, alerts
function renderTiles() {
  const r = S.readings, n = r.length;
  const avg = n ? Math.round(r.reduce((a, x) => a + x.mg, 0) / n) : 0;
  const withFood = S.spikes.filter((s) => s.meals.length).length;
  const after = r.filter((x) => x.meals.length);
  const avgAfter = after.length ? Math.round(after.reduce((a, x) => a + x.mg, 0) / after.length) : null;
  const tiles = [
    ['Readings', n, ''], ['Average', avg, 'mg/dL'], ['Avg. after eating', avgAfter == null ? '—' : avgAfter, avgAfter == null ? '' : 'mg/dL'],
    ['Spikes over ' + S.threshold, S.spikes.length, '', S.spikes.length > 0], ['Spikes with food logged', withFood, 'of ' + S.spikes.length],
  ];
  $('tiles').innerHTML = tiles.map((t) => '<div class="tile' + (t[3] ? ' hot' : '') + '"><span class="eyebrow">' + esc(t[0]) + '</span><span class="v">' + esc(t[1]) + (t[2] ? '<small>' + esc(t[2]) + '</small>' : '') + '</span></div>').join('');
}
function foodNames(r) { return r.meals.flatMap((m) => m.items.map((f) => f.name)); }
function renderSpikes() {
  const list = $('spikeList');
  $('flaggedNote').textContent = S.spikes.length ? 'Newest first. Select one to see it on the timeline.' : '';
  if (!S.spikes.length) { fan.red = false; syncCollapse('red'); list.innerHTML = '<p class="muted">No readings above ' + S.threshold + ' mg/dL.</p>'; return; }
  buildStack('red', S.spikes, 'sc red', focusReading);
}
function renderFoodTable() {
  const t = $('foodTable');
  if (!S.foodStats.length) { t.innerHTML = '<tr><td class="muted">No readings have food logged before them yet.</td></tr>'; return; }
  const rows = S.foodStats.slice(0, 15);
  t.innerHTML = '<thead><tr><th>Food</th><th class="n">Spikes</th><th class="n">Times checked</th><th class="n">Avg. reading after</th><th class="n">Avg. carbs</th></tr></thead><tbody>' +
    rows.map((f) => '<tr><td class="food">' + esc(f.name) + '</td><td class="n"><span class="rate">' + (f.spikes ? '<i style="width:' + Math.round(f.rate * 40) + 'px"></i>' : '') + f.spikes + '</span></td><td class="n">' + f.n + '</td><td class="n">' + Math.round(f.avg) + '</td><td class="n">' + Math.round(f.avgCarbs) + 'g</td></tr>').join('') + '</tbody>';
}
// ---- notifications: severity sheet
let sheetTab = 'all', sheetShowRead = true;
const SEV_LABEL = { high: 'High', medium: 'Medium', low: 'Low', notice: 'Notice' };
function severityOf(mg) {
  if (mg > S.threshold) return 'high';
  if (mg > 140) return 'medium';
  if (mg < 70) return 'low';
  return null;
}
const keyOf = (r) => r.t.getTime() + ':' + r.mg;
// 'gsf-v2-' keys start empty, so earlier dismissals no longer hide the sample notifications
const storeKey = (kind) => 'gsf-v2-' + kind + ':' + (S.bgSample ? 'sample' : 'yours');
function readStore(kind) { try { return new Set(JSON.parse(store.get(storeKey(kind)) || '[]')); } catch (e) { return new Set(); } }
function writeStore(kind, set) { store.set(storeKey(kind), JSON.stringify([...set])); }
function activeNotes() {
  const d = readStore('dismissed');
  return S.readings.filter((r) => severityOf(r.mg) && !d.has(keyOf(r))).sort((x, y) => y.t - x.t);
}
function activeNotices() { const d = readStore('dismissed'); return (S.notices || []).filter((t) => !d.has(t)); }
function unreadCount() {
  const rd = readStore('read');
  return activeNotes().filter((r) => !rd.has(keyOf(r))).length + activeNotices().filter((t) => !rd.has(t)).length;
}
function shownNotes() {
  const rd = readStore('read');
  return activeNotes().filter((r) => (sheetTab === 'all' || severityOf(r.mg) === sheetTab) && (sheetShowRead || !rd.has(keyOf(r))));
}
function markKeys(keys) { const set = readStore('read'); keys.forEach((k) => set.add(k)); writeStore('read', set); renderNotifications(false); }
function markRead(rs) { markKeys(rs.map(keyOf)); }
function dismissKeys(keys) { const set = readStore('dismissed'); keys.forEach((k) => set.add(k)); writeStore('dismissed', set); renderNotifications(false); }
function dismissNotes(rs) { dismissKeys(rs.map(keyOf)); }
function markAllShown() {
  const notices = sheetTab === 'all' || sheetTab === 'notice' ? activeNotices() : [];
  markKeys([...notices, ...shownNotes().map(keyOf)]);
}
function openSheet() {
  $('notifSheet').classList.add('open'); $('notifSheet').setAttribute('aria-hidden', 'false');
  $('scrim').hidden = false; $('bell').setAttribute('aria-expanded', 'true');
  renderSheet(); setTimeout(() => $('snClose').focus(), 50);
}
function closeSheet() {
  $('notifSheet').classList.remove('open'); $('notifSheet').setAttribute('aria-hidden', 'true');
  $('scrim').hidden = true; $('bell').setAttribute('aria-expanded', 'false');
}
function renderSheet() {
  const act = activeNotes(), notices = activeNotices(), rd = readStore('read');
  const counts = { all: act.length + notices.length, notice: notices.length, high: 0, medium: 0, low: 0 };
  act.forEach((r) => { counts[severityOf(r.mg)]++; });
  const tabs = $('snTabs'); tabs.innerHTML = '';
  for (const k of ['all', 'notice', 'high', 'medium', 'low']) {
    const b = document.createElement('button');
    b.setAttribute('role', 'tab'); b.setAttribute('aria-selected', String(sheetTab === k));
    b.textContent = (k === 'all' ? 'All' : SEV_LABEL[k] + (k === 'notice' ? 's' : '')) + ' ' + counts[k];
    b.addEventListener('click', () => { sheetTab = k; renderSheet(); });
    tabs.appendChild(b);
  }
  const shown = shownNotes(), list = $('notifList'); list.innerHTML = '';
  const showNotices = (sheetTab === 'all' || sheetTab === 'notice') ? notices.filter((t) => sheetShowRead || !rd.has(t)) : [];
  const live = act.filter((r) => r.mg > S.threshold);
  if (live.length) {
    const sum = summaryOf(live), card = document.createElement('div'); card.className = 'sn-summary';
    card.innerHTML = '<strong>' + esc(sum.title) + '</strong><p>' + esc(sum.text) + '</p>';
    list.appendChild(card);
  }
  const total = showNotices.length + shown.length;
  const anyUnread = showNotices.some((t) => !rd.has(t)) || shown.some((r) => !rd.has(keyOf(r)));
  $('snCount').textContent = total + (total === 1 ? ' notification' : ' notifications');
  $('snClear').textContent = sheetTab === 'all' ? 'Mark all as read' : 'Mark these as read';
  $('snClear').disabled = !anyUnread;
  $('snToggle').textContent = sheetShowRead ? 'Hide read' : 'Show read';
  if (!total) {
    const e = document.createElement('div'); e.className = 'sn-empty';
    e.textContent = act.length || notices.length ? 'Nothing to show here. Use "Show read" to see read notifications.' : 'You have no notifications.';
    list.appendChild(e); return;
  }
  for (const t of showNotices) {
    const item = document.createElement('div'); item.className = 'sn-item' + (rd.has(t) ? ' sn-read' : '');
    const chip = document.createElement('span'); chip.className = 'sev sev-notice'; chip.textContent = 'Notice';
    const main = document.createElement('button'); main.className = 'sn-main';
    main.innerHTML = '<span class="f">' + esc(t) + '</span>';
    main.addEventListener('click', () => markKeys([t]));
    const dis = document.createElement('button'); dis.className = 'sn-dismiss'; dis.textContent = 'Dismiss';
    dis.addEventListener('click', () => dismissKeys([t]));
    item.append(chip, main, dis); list.appendChild(item);
  }
  for (const r of shown) {
    const sev = severityOf(r.mg), isRd = rd.has(keyOf(r)), item = document.createElement('div');
    item.className = 'sn-item' + (isRd ? ' sn-read' : '');
    const chip = document.createElement('span'); chip.className = 'sev sev-' + sev; chip.textContent = SEV_LABEL[sev];
    const main = document.createElement('button'); main.className = 'sn-main';
    const foods = foodNames(r);
    main.innerHTML = '<span class="v">' + r.mg + ' mg/dL</span><span class="t">' + esc(fmtDT(r.t)) + (r.approx ? ' (approx.)' : '') + '</span>' +
      '<span class="f">' + (foods.length ? 'After ' + esc(foods.slice(0, 5).join(', ')) + (foods.length > 5 ? '…' : '') : 'No food logged before it') + '</span>';
    main.addEventListener('click', () => { markKeys([keyOf(r)]); closeSheet(); focusReading(r); });
    const dis = document.createElement('button'); dis.className = 'sn-dismiss'; dis.textContent = 'Dismiss';
    dis.setAttribute('aria-label', 'Dismiss ' + r.mg + ' mg/dL notification');
    dis.addEventListener('click', () => dismissKeys([keyOf(r)]));
    item.append(chip, main, dis); list.appendChild(item);
  }
}
function summaryOf(live) {
  const r = live[0], foods = foodNames(r);
  return {
    title: live.length + (live.length === 1 ? ' active spike' : ' active spikes') + ' over ' + S.threshold + ' mg/dL',
    text: 'Latest: ' + r.mg + ' mg/dL on ' + fmtDT(r.t) + (r.approx ? ' (approx.)' : '') + '. ' +
      (r.meals.length ? 'Eaten ' + fmtAgo(r.t - r.meals[0].t) + ' before: ' + foods.join(', ') + '.' : 'No food was logged before it.')
  };
}
function summaryToast(sum, r) {
  const t = document.createElement('div'); t.className = 'toast'; t.setAttribute('role', 'status');
  t.innerHTML = '<div class="hd"><span>' + esc(sum.title) + '</span><button aria-label="Dismiss">×</button></div><div>' + esc(sum.text) + '</div><button class="act">Show on timeline</button>';
  t.querySelector('.hd button').onclick = () => t.remove();
  t.querySelector('.act').onclick = () => { t.remove(); focusReading(r); };
  $('toasts').appendChild(t); while ($('toasts').children.length > 3) $('toasts').firstChild.remove();
  setTimeout(() => t.remove(), 12000);
}
function renderNotifications(fresh) {
  const act = activeNotes(), live = act.filter((r) => r.mg > S.threshold), unread = unreadCount();
  $('bellCount').hidden = !unread; $('bellCount').textContent = unread;
  if ($('notifSheet').classList.contains('open')) renderSheet();
  if (fresh && live.length) { const r = live[0]; setTimeout(() => summaryToast(summaryOf(live), r), 300); }
}
function toast(r) {
  const sev = severityOf(r.mg), t = document.createElement('div'); t.className = 'toast'; t.setAttribute('role', 'status');
  t.innerHTML = '<div class="hd"><span>' + SEV_LABEL[sev] + ': <span class="num">' + r.mg + '</span> mg/dL</span><button aria-label="Dismiss">×</button></div><div class="muted">' + esc(fmtDT(r.t)) + '</div><div>' +
    (r.meals.length ? 'After ' + esc(foodNames(r).join(', ')) : 'No food logged before it') + '</div><button class="act">Show on timeline</button>';
  t.querySelector('.hd button').onclick = () => t.remove();
  t.querySelector('.act').onclick = () => { t.remove(); focusReading(r); };
  $('toasts').appendChild(t); while ($('toasts').children.length > 3) $('toasts').firstChild.remove();
  setTimeout(() => t.remove(), 9000);
}
function focusReading(r) {
  S.focus = r; S.span = 3; S.viewEnd = new Date(r.t.getFullYear(), r.t.getMonth(), r.t.getDate() + 2);
  syncSeg(); drawTimeline(); $('timeline').scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start' });
}

// ------------------------------------------------------------------ overlap warnings
function renderWarnings() {
  const w = [];
  if (S.readings.length && S.foods.length) {
    const r0 = Math.min(...S.readings.map((r) => +r.t)), r1 = Math.max(...S.readings.map((r) => +r.t));
    const f0 = Math.min(...S.foods.map((f) => +f.t)), f1 = Math.max(...S.foods.map((f) => +f.t));
    if (r1 < f0 - DAY || f1 < r0 - DAY) w.push('The two files cover different dates (blood sugar ' + fmtDay(new Date(r0)) + ' – ' + fmtDay(new Date(r1)) + ', food ' + fmtDay(new Date(f0)) + ' – ' + fmtDay(new Date(f1)) + '), so no readings can be matched to meals. Export both apps for the same weeks.');
  }
  if (S.foodSlotTimed) w.push((S.foodApp === 'Food log' ? 'This food log' : S.foodApp) + ' records meals by name (Breakfast, Lunch, Dinner, Snacks) instead of the time you ate, so meal times are estimated: breakfast 8 AM, lunch 12:30 PM, dinner 6:30 PM, snacks 3:30 PM. Matches to readings are rougher as a result.');
  if (S.foodMealTotals) w.push('This export has meal totals only, so the foods list shows meals instead of individual foods.');
  if (S.readings.some((r) => r.approx)) w.push('Reading times from the mySugr PDF are estimated from the report grid and may be off by up to an hour. A mySugr CSV export gives exact times.');
  if (!S.bgSample && !S.foodSample) {} else if (S.bgSample !== S.foodSample) w.push('One file is still the sample data. Load both of your own files to match your readings with your meals.');
  S.notices = w;
}

// ------------------------------------------------------------------ orchestration
const fan = { yellow: false, red: false };
const STEP = 6, ANGLE = 100 * Math.PI / 180;   // closed stack steps back 6 px per card, 100 degrees from vertical
function syncCollapse(kind) {
  const b = $(kind === 'red' ? 'spikeCollapse' : 'stackCollapse'); if (!b) return;
  b.disabled = false; b.setAttribute('aria-expanded', String(fan[kind]));
  b.querySelector('span').textContent = fan[kind] ? 'Collapse all' : 'Expand all';
  b.querySelector('svg').style.transform = fan[kind] ? 'rotate(180deg)' : '';
}
function buildStack(kind, items, cls, pick) {
  const box = $(kind === 'red' ? 'spikeList' : 'stack');
  box.innerHTML = '';
  items.forEach((r) => {
    const foods = foodNames(r), c = document.createElement('button');
    c.className = cls; c.setAttribute('aria-label', r.mg + ' mg/dL, ' + fmtDT(r.t));
    c.innerHTML = '<span class="v">' + r.mg + ' <small>mg/dL</small></span><span class="t">' + esc(fmtDT(r.t)) + (r.approx ? ' (approx.)' : '') + '</span>' +
      '<span class="f">' + (foods.length ? esc(foods.slice(0, 3).join(', ')) + (foods.length > 3 ? '…' : '') : 'No food logged before it') + '</span>';
    c.addEventListener('click', (e) => { e.stopPropagation(); if (!fan[kind]) toggleStack(kind); else pick(r); });
    box.appendChild(c);
  });
  layoutStack(kind, false);
}
function renderStack() {
  const rs = S.readings.filter((r) => r.mg >= 140 && r.mg <= 180).sort((a, b) => b.t - a.t);
  if (!rs.length) { fan.yellow = false; $('stack').innerHTML = ''; syncCollapse('yellow'); $('stackNote').textContent = 'No readings between 140 and 180 mg/dL.'; layoutStack('yellow', false); return; }
  $('stackNote').textContent = rs.length + (rs.length === 1 ? ' reading' : ' readings') + '. Tap the stack to fan it out.';
  buildStack('yellow', rs, 'sc', focusReading);
}
function toggleStack(kind) {
  fan[kind] = !fan[kind];
  if (kind === 'yellow') $('stackNote').textContent = fan.yellow ? 'Tap a card to see it on the timeline. Tap the empty space to close the stack.' : 'Tap the stack to fan it out.';
  layoutStack(kind, true);
}
function layoutStack(kind, animate) {
  const box = $(kind === 'red' ? 'spikeList' : 'stack'), cards = [...box.children], n = cards.length, f = fan[kind];
  const flip = !!(animate && window.gsap && n);
  if (flip) window.gsap.killTweensOf(cards);
  const first = flip ? cards.map((c) => c.getBoundingClientRect()) : null;
  const h0 = flip ? box.offsetHeight : 0;
  if (flip) window.gsap.killTweensOf(box);
  box.classList.toggle('nogsap', !window.gsap);
  box.classList.toggle('expanded', f);
  // closed: one row of full cards across the box; the rest stack at the far right of that row, stepping back at ANGLE
  const cols = Math.max(1, Math.floor((box.clientWidth + 12) / 272)), topN = n > cols ? cols - 1 : n;
  const hiding = [];
  cards.forEach((c, i) => {
    c.style.zIndex = f ? '' : n - i;
    if (f) { c.style.left = ''; c.style.top = ''; c.style.display = ''; }
    else if (i < topN) { c.style.left = i * 272 + 'px'; c.style.top = '8px'; c.style.display = ''; }
    else {
      const j = i - topN;
      c.style.left = topN * 272 + j * STEP * Math.sin(ANGLE) + 'px';
      c.style.top = 8 + j * STEP * Math.cos(ANGLE) + 'px';
      if (j >= 6) { if (flip) { hiding.push(c); c.style.display = ''; } else c.style.display = 'none'; }
      else c.style.display = '';
    }
    if (window.gsap) window.gsap.set(c, { x: 0, y: 0, rotation: 0 }); else c.style.transform = '';
  });
  if (flip) {
    // container grows or shrinks over the same 0.8 s
    const h1 = box.offsetHeight;
    // expanding would push the cards below the screen: bring the Flagged spikes section to the top
    if (f && box.getBoundingClientRect().top + h1 > window.innerHeight) $('flagged').scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start' });
    window.gsap.fromTo(box, { height: h0 }, { height: h1, duration: 0.8, ease: 'power2.inOut', onComplete: () => { box.style.height = ''; } });
    // FLIP: glide each card from its old spot to its new one, 0.8 s quadratic in-out, with a fade in (expand) or fade out (collapse)
    const last = cards.map((c) => c.getBoundingClientRect());
    cards.forEach((c, i) => {
      // 80 ms between cards: first to last when expanding, last to first when collapsing
      const d = { ease: 'power2.inOut', duration: 0.8, delay: (f ? i : n - 1 - i) * 0.08 };
      if (hiding.includes(c)) { window.gsap.to(c, { ...d, opacity: 0, onComplete: () => { c.style.display = 'none'; } }); return; }
      if (!first[i].width || !last[i].width) { window.gsap.fromTo(c, { opacity: 0 }, { ...d, opacity: 1 }); return; }
      window.gsap.fromTo(c, { x: first[i].left - last[i].left, y: first[i].top - last[i].top, opacity: f ? 0 : 1 }, { ...d, x: 0, y: 0, opacity: 1 });
    });
  }
  syncCollapse(kind);
}
$('stack').addEventListener('click', (e) => { if (e.target === $('stack')) toggleStack('yellow'); });
$('spikeList').addEventListener('click', (e) => { if (e.target === $('spikeList')) toggleStack('red'); });
$('stackCollapse').addEventListener('click', (e) => { e.stopPropagation(); toggleStack('yellow'); });
$('spikeCollapse').addEventListener('click', () => toggleStack('red'));
window.addEventListener('resize', () => { if (!fan.yellow) layoutStack('yellow', false); if (!fan.red) layoutStack('red', false); });
function renderAll(fresh) {
  analyse(); renderWarnings(); renderStack(); renderTiles(); drawTimeline(); renderSpikes(); renderFoodTable(); drawScatter(); renderNotifications(fresh);
  $('bgInfo').textContent = S.readings.length + ' readings' + (S.readings.length ? ', ' + fmtDay(S.readings[0].t) + ' – ' + fmtDay(S.readings[S.readings.length - 1].t) : '');
  $('foodInfo').textContent = S.foods.length + ' foods in ' + S.meals.length + ' meals' + (S.meals.length ? ', ' + fmtDay(S.meals[0].t) + ' – ' + fmtDay(S.meals[S.meals.length - 1].t) : '');
}
const ICON_KIND = { pdf: 'PDF', xlsx: 'XLS', xls: 'XLS', csv: 'CSV', txt: 'TXT', tsv: 'TSV' };
function setFileIcon(id, fileName) {
  const ext = (String(fileName).match(/\.([a-z]+)$/i) || [])[1];
  const k = ICON_KIND[(ext || '').toLowerCase()] || 'FILE';
  const box = $(id); if (!box) return;
  box.innerHTML = '<svg class="ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" aria-hidden="true"><path d="M6 2h8l5 5v13a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2z"/><path d="M14 2v5h5"/><text x="12" y="18" text-anchor="middle" font-size="5.5" font-weight="700" fill="currentColor" stroke="none" font-family="Oswald,sans-serif">' + k + '</text></svg>';
}
function setChip(id, sample, err) { const c = $(id); c.className = 'chip ' + (err ? 'err' : sample ? 'sample' : 'yours'); c.textContent = err ? 'Could not read' : sample ? 'Sample data' : 'Your file'; }
function syncSeg() { document.querySelectorAll('#timeline .seg button').forEach((b) => b.setAttribute('aria-pressed', String(+b.dataset.span === S.span))); }

async function loadBG(file) {
  try {
    const isPdf = /\.pdf$/i.test(file.name) || file.type === 'application/pdf';
    const rs = isPdf ? await parseMySugrPDF(await file.arrayBuffer())
      : firstThatReads(sheetsOf(file.name, isTextName(file.name) ? await file.text() : await file.arrayBuffer()), readGlucoseTable);
    S.readings = rs.sort((a, b) => a.t - b.t); S.bgSample = false; $('bgName').textContent = file.name; setFileIcon('bgIcon', file.name); setChip('bgChip', false);
    S.focus = null; S.viewEnd = null; renderAll(true);
  } catch (e) { setChip('bgChip', false, true); $('bgInfo').textContent = e.message; }
}
function useFood(res, name, sample) {
  S.foods = res.foods; S.meals = buildMeals(res.foods); S.foodApp = res.app; S.foodSlotTimed = res.slotTimed; S.foodMealTotals = res.mealTotals;
  S.foodSample = sample; $('foodName').textContent = name; setFileIcon('foodIcon', name); setChip('foodChip', sample);
  $('foodApp').textContent = res.app === 'Food log' ? 'Read as a general food log' : 'Detected: ' + res.app;
  S.focus = null; S.viewEnd = null;
}
async function loadFood(file) {
  try {
    const res = firstThatReads(sheetsOf(file.name, isTextName(file.name) ? await file.text() : await file.arrayBuffer()), readFoodTable);
    useFood(res, file.name, false); renderAll(true);
  } catch (e) { setChip('foodChip', false, true); $('foodInfo').textContent = e.message; }
}
const SAMPLES = { MacroFactor: 'MacroFactor-synthetic.csv', Cronometer: 'Cronometer-synthetic.csv', MyFitnessPal: 'MyFitnessPal-synthetic.csv', 'Lose It!': 'LoseIt-synthetic.csv' };
async function loadFoodSample(app) {
  const f = SAMPLES[app]; const r = await fetch('synthetic/' + f); if (!r.ok) throw new Error('sample missing');
  const data = isTextName(f) ? await r.text() : await r.arrayBuffer();
  useFood(firstThatReads(sheetsOf(f, data), readFoodTable), f, true);
  document.querySelectorAll('#sampleApps button').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.app === app)));
}
$('bgFile').addEventListener('change', (e) => e.target.files[0] && loadBG(e.target.files[0]));
$('foodFile').addEventListener('change', (e) => e.target.files[0] && loadFood(e.target.files[0]));
document.querySelectorAll('#timeline .seg button').forEach((b) => b.addEventListener('click', () => { S.span = +b.dataset.span; S.focus = null; syncSeg(); drawTimeline(); }));
$('prev').addEventListener('click', () => { const vr = viewRange(); S.viewEnd = new Date(+vr[1] - S.span * DAY); S.focus = null; drawTimeline(); });
$('next').addEventListener('click', () => { const vr = viewRange(); S.viewEnd = new Date(+vr[1] + S.span * DAY); S.focus = null; drawTimeline(); });
$('threshold').addEventListener('change', (e) => { const v = +e.target.value; if (v >= 100 && v <= 400) { S.threshold = v; renderAll(false); } });
$('window').addEventListener('change', (e) => { S.windowMin = +e.target.value; renderAll(false); });
$('bell').addEventListener('click', () => ($('notifSheet').classList.contains('open') ? closeSheet() : openSheet()));
$('snClose').addEventListener('click', closeSheet);
$('scrim').addEventListener('click', closeSheet);
$('snClear').addEventListener('click', markAllShown);
$('snToggle').addEventListener('click', () => { sheetShowRead = !sheetShowRead; renderSheet(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && $('notifSheet').classList.contains('open')) { closeSheet(); $('bell').focus(); } });
// redraw each chart whenever its own box changes width (window resizes, panel changes, the sheet, rotation)
let rw;
const chartRO = new ResizeObserver(() => { clearTimeout(rw); rw = setTimeout(() => { drawTimeline(); drawScatter(); }, 60); });
chartRO.observe($('chart')); chartRO.observe($('scatter'));

async function boot() {
  try {
    const csv = await fetch('synthetic/mySugr-synthetic.csv').then((r) => { if (!r.ok) throw new Error('sample missing'); return r.text(); });
    S.readings = parseMySugrCSV(csv).sort((a, b) => a.t - b.t);
    await loadFoodSample('MacroFactor');
    renderAll(true);
  } catch (e) {
    $('bgInfo').textContent = 'The sample data could not be loaded. Load your own files above.';
  }
}
document.querySelectorAll('#sampleApps button').forEach((b) => b.addEventListener('click', async () => {
  try { await loadFoodSample(b.dataset.app); renderAll(false); } catch (e) { $('foodInfo').textContent = 'The sample could not be loaded.'; }
}));
boot();
})();
