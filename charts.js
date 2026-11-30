// Canvas chart renderer for the results visualizer. No dependencies.
// One layout for the screen, present mode and PNG export: everything is laid out on a logical canvas 960 units wide
// (height = whatever the target needs) and the caller scales the context to the real pixel size, so an export at
// 1920×1080 @2x is the same picture as the on-screen preview, only sharper.
// Arabic: the browser shapes and orders the text (canvas fillText, direction = rtl); the layout itself is mirrored.
export const LOGICAL_W = 960;
export const FONT = '"SvSans", "Segoe UI", Tahoma, Arial, sans-serif';
export const C = {
  ink: '#0a2540', soft: '#28415f', muted: '#5d7591', grid: '#e3eaf3', axis: '#b6c6d8', blue: '#135ca8',
  neutral: '#b7c1cc', other: '#7d93ab', track: '#eef3f8'
};
// colour-blind-safe categorical palette (Okabe–Ito order), with the platform blue and navy in place of its blue / black
export const CATEGORICAL = ['#135CA8', '#E69F00', '#56B4E9', '#009E73', '#CC79A7', '#D55E00', '#0A2540', '#B8A21E'];
const RAMP = ['#0b3c74', '#135ca8', '#3a7fc1', '#6aa3d8', '#9cc3e8'];

const rgb = h => { const n = parseInt(h.slice(1), 16); return [n >> 16 & 255, n >> 8 & 255, n & 255]; };
const hex = a => '#' + a.map(v => Math.round(v).toString(16).padStart(2, '0')).join('');
const lerp = (a, b, t) => hex(rgb(a).map((v, i) => v + (rgb(b)[i] - v) * t));
const along = (list, t) => { const p = Math.max(0, Math.min(1, t)) * (list.length - 1), i = Math.min(list.length - 2, Math.floor(p)); return lerp(list[i], list[i + 1], p - i); };
// sequential blue ramp for ordinal scales (dark = first option / rank 1)
export const ramp = k => (k <= 1 ? [C.blue] : Array.from({ length: k }, (_, i) => along(RAMP, i / (k - 1))));
export const heat = (t, neutral) => along(neutral ? ['#f4f6f8', '#cdd3da', '#7f8a96'] : ['#f2f7fc', '#a9cbeb', '#3a7fc1', '#0b3c74'], t);
export const luminance = h => { const [r, g, b] = rgb(h).map(v => { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
const onColor = h => (luminance(h) < 0.33 ? '#ffffff' : C.ink);

export async function fontsReady() {
  if (typeof document === 'undefined' || !document.fonts) return;
  await Promise.all(['400', '600'].map(w => document.fonts.load(`${w} 16px "SvSans"`, 'Aa 0123 عربي ٪')));
  await document.fonts.ready;
}

const font = (ctx, size, weight = 400) => { ctx.font = `${weight} ${Math.round(size * 10) / 10}px ${FONT}`; };
export function wrap(ctx, text, maxW, maxLines = 99) {
  const words = String(text == null ? '' : text).replace(/\s+/g, ' ').trim().split(' ');
  const lines = []; let cur = '';
  for (const w of words) {
    const t = cur ? cur + ' ' + w : w;
    if (!cur || ctx.measureText(t).width <= maxW) cur = t; else { lines.push(cur); cur = w; }
  }
  if (cur) lines.push(cur);
  const out = [];
  for (let l of lines) {                       // a single word wider than the box: break it
    while (l.length > 1 && ctx.measureText(l).width > maxW) {
      let k = l.length - 1; while (k > 1 && ctx.measureText(l.slice(0, k)).width > maxW) k--;
      out.push(l.slice(0, k)); l = l.slice(k);
    }
    out.push(l);
  }
  if (out.length <= maxLines) return out;
  const keep = out.slice(0, maxLines); let last = keep[maxLines - 1];
  while (last.length > 1 && ctx.measureText(last + '…').width > maxW) last = last.slice(0, -1).trimEnd();
  keep[maxLines - 1] = last + '…';
  return keep;
}

// In right-to-left text, keep dates and ranges (2026-11-30, 2023–2024, 1/2) in their own left-to-right isolate (LRI … PDI):
// otherwise "2026-11-30" is shown as "30-11-2026". Plain numbers are left alone ("Q10", "IPSAS 43" already render correctly,
// and isolating them would detach them from their Latin prefix).
export const isolateNumbers = s => String(s).replace(/\d+(?:[-–/]\d+)+/g, m => '⁦' + m + '⁩');

// Drawing helpers that mirror the layout for right-to-left charts: x is always given as in a left-to-right layout.
function painter(ctx, W, rtl, hits) {
  const X = x => (rtl ? W - x : x);
  return {
    X,
    rect(x, y, w, h, color) { if (w <= 0 || h <= 0) return; ctx.fillStyle = color; ctx.fillRect(rtl ? W - x - w : x, y, w, h); },
    text(s, x, y, align = 'start', dir) {
      ctx.direction = dir || (rtl ? 'rtl' : 'ltr');
      if (ctx.direction === 'rtl') s = isolateNumbers(s);
      ctx.textAlign = align === 'center' ? 'center' : ((align === 'start') !== rtl ? 'left' : 'right');
      ctx.fillText(s, X(x), y);
    },
    hit(x, y, w, h, tip) { if (tip) hits.push({ x: rtl ? W - x - w : x, y, w, h, tip }); }
  };
}

const PAD = 34;
function header(ctx, spec, W, d) {
  let y = PAD; const tw = W - 2 * PAD;
  const lines = (txt, size, weight, lh, max, color, gap) => {
    if (!txt) return;
    y += gap; font(ctx, size, weight);
    const L = wrap(ctx, txt, tw, max);
    if (d) { ctx.fillStyle = color; L.forEach((l, i) => d.text(l, PAD, y + lh / 2 + i * lh)); }
    y += L.length * lh;
  };
  if (spec.title) { if (d) d.rect(PAD, y, 36, 3, C.blue); y += 12; }
  lines(spec.title, 23, 600, 30, 2, C.ink, 0);
  lines(spec.question, 14.5, 400, 20, 3, C.soft, spec.title ? 4 : 0);
  lines(spec.subtitle, 12.5, 400, 17, 3, C.muted, spec.title || spec.question ? 8 : 0);
  return y;
}
function bottomArea(ctx, spec, W, H, d) {
  let bottom = H - PAD;
  if (spec.footer) {
    bottom = H - 50;
    if (d) { d.rect(PAD, H - 40, W - 2 * PAD, 1, C.grid); font(ctx, 11.5, 400); ctx.fillStyle = C.muted; d.text(wrap(ctx, spec.footer, W - 2 * PAD, 1)[0], PAD, H - 24); }
  }
  if (spec.note) {
    font(ctx, 12, 400); const L = wrap(ctx, spec.note, W - 2 * PAD, 2);
    bottom -= L.length * 16 + 8;
    if (d) { ctx.fillStyle = C.muted; L.forEach((l, i) => d.text(l, PAD, bottom + 16 + i * 16)); }
  }
  return bottom;
}

// Natural height of a chart for the on-screen preview (exports use the preset size instead).
export function naturalHeight(ctx, spec, W = LOGICAL_W) {
  const top = header(ctx, spec, W, null) + 18;
  const n = Math.max(1, (spec.rows || spec.categories || spec.bars || (spec.table && spec.table.rows) || []).length);
  const plot = { hbar: 24 + n * 38, bar: 330, pie: Math.max(290, n * 34), donut: Math.max(290, n * 34), table: (n + 1) * 32 + 6,
    stacked: 56 + n * 36 + 24, heatmap: 70 + n * 34 }[spec.type] || 320;
  const bottom = (spec.footer ? 50 : PAD) + (spec.note ? 42 : 0);
  return Math.round(Math.max(300, top + (spec.empty ? 140 : plot) + bottom));
}

// spec: { type: hbar|bar|pie|donut|table|stacked|heatmap, lang, title, question, subtitle, note, footer, background (null = transparent),
//         categories [{label,count,pct,color,tip}] | bars [{label,frac,text,color,tip}] + axis | rows/series | table, empty }
// Returns { hits } — hover regions in logical units.
export function renderChart(ctx, spec, W, H) {
  const rtl = spec.lang === 'ar', hits = [], d = painter(ctx, W, rtl, hits);
  ctx.save();
  ctx.clearRect(0, 0, W, H);
  if (spec.background) { ctx.fillStyle = spec.background; ctx.fillRect(0, 0, W, H); }
  ctx.textBaseline = 'middle';
  const top = header(ctx, spec, W, d) + 18, bottom = bottomArea(ctx, spec, W, H, d);
  const box = { x: PAD, y: top, w: W - 2 * PAD, h: Math.max(60, bottom - top), nLabel: spec.nLabel };
  if (spec.empty) { font(ctx, 15, 400); ctx.fillStyle = C.muted; d.text(spec.empty, W / 2, box.y + box.h / 2, 'center'); }
  else if (spec.type === 'hbar') hbars(ctx, d, box, spec.bars, spec.axis);
  else if (spec.type === 'bar') vbars(ctx, d, box, spec.categories);
  else if (spec.type === 'pie' || spec.type === 'donut') pie(ctx, d, box, spec, hits);
  else if (spec.type === 'table') table(ctx, d, box, spec.table);
  else if (spec.type === 'stacked') stacked(ctx, d, box, spec);
  else if (spec.type === 'heatmap') heatmap(ctx, d, box, spec);
  ctx.restore();
  return { hits };
}

const ticks100 = [0, .25, .5, .75, 1].map(f => ({ f, label: Math.round(f * 100) + '%' }));
export const pctText = p => Math.round(p * 100) + '%';

// horizontal bars: rows [{label, frac 0..1, text, color, tip, muted}], axis [{f, label}]
// When the content is shorter than the box (a few rows on a 16:9 slide), it is placed a little above the middle.
const settle = (box, used) => ({ ...box, y: box.y + Math.max(0, (box.h - used) / 2) * 0.6, h: Math.min(box.h, used) });

function hbars(ctx, d, box, rows, axis = ticks100) {
  const n = Math.max(1, rows.length), axisH = axis ? 24 : 0;
  const rowH = Math.min(64, (box.h - axisH) / n), fs = Math.max(8.5, Math.min(13.5, rowH * 0.52));
  box = settle(box, rowH * n + axisH);
  font(ctx, fs, 400);
  const labelW = Math.min(box.w * 0.42, Math.max(40, ...rows.map(r => ctx.measureText(r.label).width)) + 6);
  font(ctx, fs - 0.5, 600);
  const valW = Math.max(24, ...rows.map(r => ctx.measureText(r.text).width)) + 12;
  const tx = box.x + labelW + 14, tw = Math.max(40, box.w - labelW - 14 - valW), y0 = box.y, y1 = box.y + rowH * n;
  if (axis) axis.forEach(a => {
    d.rect(tx + a.f * tw - 0.5, y0, 1, y1 - y0, a.f === 0 ? C.axis : C.grid);
    font(ctx, 11, 400); ctx.fillStyle = C.muted; d.text(a.label, tx + a.f * tw, y1 + 13, 'center', 'ltr');
  });
  rows.forEach((r, i) => {
    const cy = y0 + i * rowH + rowH / 2, lh = fs * 1.25;
    font(ctx, fs, 400); ctx.fillStyle = r.muted ? C.muted : C.soft;
    const L = wrap(ctx, r.label, labelW, rowH >= 36 ? 2 : 1);
    L.forEach((l, k) => d.text(l, box.x, cy + (k - (L.length - 1) / 2) * lh));
    const bh = Math.max(3, Math.min(32, rowH * 0.6)), bw = r.frac > 0 ? Math.max(2, r.frac * tw) : 0;
    d.rect(tx, cy - bh / 2, bw, bh, r.color);
    font(ctx, fs - 0.5, 600); ctx.fillStyle = C.ink; d.text(r.text, tx + bw + 7, cy, 'start', 'ltr');
    d.hit(box.x, y0 + i * rowH, box.w, rowH, r.tip);
  });
}

// vertical bars: categories [{label, count, pct, color, tip}], 0–100 % scale
function vbars(ctx, d, box, cats) {
  const n = Math.max(1, cats.length), axisW = 42, x0 = box.x + axisW, w = box.w - axisW, slot = w / n;
  const bw = Math.min(88, slot * 0.56), fs = Math.max(9, Math.min(12.5, slot / 7));
  font(ctx, fs, 400);
  const labLines = cats.map(c => wrap(ctx, c.label, slot - 8, 3)), labH = Math.max(1, ...labLines.map(l => l.length)) * fs * 1.3 + 12;
  const yTop = box.y + 34, yBot = box.y + box.h - labH, hh = Math.max(30, yBot - yTop);
  ticks100.forEach(t => {
    const y = yBot - t.f * hh;
    d.rect(x0, y - 0.5, w, 1, t.f === 0 ? C.axis : C.grid);
    font(ctx, 11, 400); ctx.fillStyle = C.muted; d.text(t.label, x0 - 8, y, 'end', 'ltr');
  });
  cats.forEach((c, i) => {
    const cx = x0 + slot * (i + 0.5), bh = c.pct * hh;
    d.rect(cx - bw / 2, yBot - bh, bw, bh, c.color);
    font(ctx, Math.min(12.5, fs + 0.5), 600); ctx.fillStyle = C.ink;
    const one = `${pctText(c.pct)} (${c.count})`;
    if (ctx.measureText(one).width <= slot - 4) d.text(one, cx, yBot - bh - 11, 'center', 'ltr');
    else { d.text(`(${c.count})`, cx, yBot - bh - 10, 'center', 'ltr'); d.text(pctText(c.pct), cx, yBot - bh - 25, 'center', 'ltr'); }
    font(ctx, fs, 400); ctx.fillStyle = C.soft;
    labLines[i].forEach((l, k) => d.text(l, cx, yBot + 12 + k * fs * 1.3, 'center'));
    d.hit(x0 + slot * i, box.y, slot, box.h, c.tip);
  });
}

// pie / donut with a labelled list next to it (direct labels; no separate legend)
function pie(ctx, d, box, spec, hits) {
  const cats = spec.categories, donut = spec.type === 'donut', total = cats.reduce((s, c) => s + c.count, 0);
  const r = Math.max(40, Math.min(box.h, box.w * 0.42) / 2 - 6), ri = donut ? r * 0.58 : 0;
  const cx = d.X(box.x + r + 8), cy = box.y + box.h / 2;
  let a = -Math.PI / 2;
  const bounds = [];
  cats.forEach(c => {
    if (!c.count) return;
    const a1 = a + (c.count / total) * Math.PI * 2;
    ctx.beginPath(); ctx.arc(cx, cy, r, a, a1);
    if (donut) ctx.arc(cx, cy, ri, a1, a, true); else ctx.lineTo(cx, cy);
    ctx.closePath(); ctx.fillStyle = c.color; ctx.fill();
    hits.push({ arc: true, cx, cy, r0: ri, r1: r, a0: a, a1, tip: c.tip });
    bounds.push({ a0: a, a1, c });
    a = a1;
  });
  // separators: background colour, or cut out when the background is transparent
  if (bounds.length > 1) {
    ctx.save(); ctx.lineWidth = 2;
    if (spec.background) ctx.strokeStyle = spec.background; else { ctx.globalCompositeOperation = 'destination-out'; ctx.strokeStyle = '#000'; }
    bounds.forEach(b => { ctx.beginPath(); ctx.moveTo(cx + Math.cos(b.a0) * ri, cy + Math.sin(b.a0) * ri); ctx.lineTo(cx + Math.cos(b.a0) * (r + 1), cy + Math.sin(b.a0) * (r + 1)); ctx.stroke(); });
    ctx.restore();
  }
  bounds.forEach(b => {
    if (b.a1 - b.a0 < 0.36) return;
    const m = (b.a0 + b.a1) / 2, rr = donut ? (r + ri) / 2 : r * 0.64;
    font(ctx, 13, 600); ctx.fillStyle = onColor(b.c.color); ctx.direction = 'ltr'; ctx.textAlign = 'center';
    ctx.fillText(pctText(b.c.pct), cx + Math.cos(m) * rr, cy + Math.sin(m) * rr);
  });
  if (donut && spec.center) {
    ctx.direction = 'ltr'; ctx.textAlign = 'center';
    font(ctx, 30, 600); ctx.fillStyle = C.ink; ctx.fillText(String(spec.center.value), cx, cy - 7);
    font(ctx, 12, 400); ctx.fillStyle = C.muted; ctx.direction = spec.lang === 'ar' ? 'rtl' : 'ltr'; ctx.fillText(spec.center.label, cx, cy + 17);
  }
  // labelled list
  const lx = box.x + 2 * r + 44, lw = Math.min(460, box.w - (2 * r + 44)), n = Math.max(1, cats.length);
  const rowH = Math.min(46, box.h / n), fs = Math.max(9, Math.min(13.5, rowH * 0.5)), y0 = cy - (rowH * n) / 2;
  font(ctx, fs - 0.5, 600);
  const valW = Math.max(...cats.map(c => ctx.measureText(`${pctText(c.pct)} (${c.count})`).width), 30) + 8;
  cats.forEach((c, i) => {
    const yc = y0 + i * rowH + rowH / 2, sw = Math.min(12, rowH * 0.5);
    d.rect(lx, yc - sw / 2, sw, sw, c.color);
    font(ctx, fs, 400); ctx.fillStyle = C.soft;
    const L = wrap(ctx, c.label, lw - sw - 10 - valW, rowH >= 36 ? 2 : 1), lh = fs * 1.25;
    L.forEach((l, k) => d.text(l, lx + sw + 9, yc + (k - (L.length - 1) / 2) * lh));
    font(ctx, fs - 0.5, 600); ctx.fillStyle = C.ink; d.text(`${pctText(c.pct)} (${c.count})`, lx + lw, yc, 'end', 'ltr');
    d.hit(lx, y0 + i * rowH, lw, rowH, c.tip);
  });
}

// data table: { head: [...], rows: [[...]], align: ['start','end',…] }
function table(ctx, d, box, t) {
  const n = t.rows.length + 1, rowH = Math.min(40, box.h / n), fs = Math.max(8.5, Math.min(13, rowH * 0.45));
  box = settle(box, rowH * n);
  const widths = t.head.map((h, j) => {
    if (j === 0) return 0;
    font(ctx, fs, 600); let w = ctx.measureText(h).width;
    font(ctx, fs, 400); t.rows.forEach(r => { w = Math.max(w, ctx.measureText(String(r[j])).width); });
    return w + 26;
  });
  widths[0] = Math.max(120, box.w - widths.slice(1).reduce((s, v) => s + v, 0));
  const xs = []; widths.reduce((x, w, j) => { xs[j] = x; return x + w; }, box.x);
  const cell = (s, j, y, weight, color) => {
    font(ctx, fs, weight); ctx.fillStyle = color;
    if (j === 0) d.text(wrap(ctx, s, widths[0] - 10, 1)[0], xs[0], y);
    else d.text(String(s), xs[j] + widths[j] - 2, y, 'end', /^[\d.,%()\s–—-]+$/.test(String(s)) ? 'ltr' : undefined);
  };
  t.head.forEach((h, j) => cell(h, j, box.y + rowH / 2, 600, C.muted));
  d.rect(box.x, box.y + rowH - 1, box.w, 1, C.axis);
  t.rows.forEach((r, i) => {
    const y = box.y + (i + 1) * rowH;
    r.forEach((v, j) => cell(v, j, y + rowH / 2, j === 0 ? 400 : (t.bold && t.bold[j] ? 600 : 400), j === 0 ? C.soft : C.ink));
    d.rect(box.x, y + rowH - 1, box.w, 1, C.grid);
  });
}

// legend (series swatches) flowing across the top; returns its height
function legend(ctx, d, box, series, draw) {
  font(ctx, 12.5, 400);
  let x = box.x, y = box.y + 9, lines = 1;
  series.forEach(s => {
    const w = 11 + 7 + ctx.measureText(s.label).width + 20;
    if (x + w > box.x + box.w && x > box.x) { x = box.x; y += 22; lines++; }
    if (draw) { d.rect(x, y - 5.5, 11, 11, s.color); ctx.fillStyle = C.soft; d.text(s.label, x + 18, y); }
    x += w;
  });
  return lines * 22 + 10;
}

// shared row layout of the 100 % stacked bar and the heatmap
function rowFrame(ctx, box, rows, top, extraBottom) {
  const n = Math.max(1, rows.length), rowH = Math.min(56, (box.h - top - extraBottom) / n);
  const fs = Math.max(8, Math.min(13.5, rowH * 0.52));
  font(ctx, fs, 400);
  const labelW = Math.min(box.w * 0.36, Math.max(60, ...rows.map(r => ctx.measureText(r.label).width)) + 6);
  font(ctx, Math.min(11.5, fs), 400);
  const nW = Math.max(...rows.map(r => ctx.measureText(`${box.nLabel || 'n'} = ${r.base}`).width), 30) + 12;
  const tx = box.x + labelW + 12, tw = Math.max(60, box.w - labelW - 12 - nW);
  return { n, rowH, fs, labelW, nW, tx, tw, y0: box.y + top };
}
function rowLabel(ctx, d, box, f, r, i) {
  const cy = f.y0 + i * f.rowH + f.rowH / 2, lh = f.fs * 1.22;
  font(ctx, f.fs, 400); ctx.fillStyle = C.soft;
  const L = wrap(ctx, r.label, f.labelW, f.rowH >= 34 ? 2 : 1);
  L.forEach((l, k) => d.text(l, box.x, cy + (k - (L.length - 1) / 2) * lh));
  font(ctx, Math.min(11.5, f.fs), 400); ctx.fillStyle = C.muted; d.text(`${box.nLabel || 'n'} = ${r.base}`, box.x + box.w, cy, 'end');
  d.hit(box.x, f.y0 + i * f.rowH, f.labelW, f.rowH, r.tip);
  return cy;
}

// 100 % stacked horizontal bars: series [{label,color}], rows [{label, tip, base, values: [count per series]}]
function stacked(ctx, d, box, spec) {
  const lg0 = legend(ctx, d, box, spec.series, false), f0 = rowFrame(ctx, box, spec.rows, lg0, 24);
  box = settle(box, lg0 + f0.rowH * f0.n + 24);
  const lg = legend(ctx, d, box, spec.series, true);
  const f = rowFrame(ctx, box, spec.rows, lg, 24), y1 = f.y0 + f.rowH * f.n;
  ticks100.forEach(t => { d.rect(f.tx + t.f * f.tw - 0.5, f.y0, 1, y1 - f.y0, t.f === 0 || t.f === 1 ? C.axis : C.grid); font(ctx, 11, 400); ctx.fillStyle = C.muted; d.text(t.label, f.tx + t.f * f.tw, y1 + 13, 'center', 'ltr'); });
  spec.rows.forEach((r, i) => {
    const cy = rowLabel(ctx, d, box, f, r, i), bh = Math.max(3, Math.min(34, f.rowH * 0.66));
    if (!r.base) { d.rect(f.tx, cy - bh / 2, f.tw, bh, C.track); return; }
    let x = f.tx;
    r.values.forEach((v, k) => {
      if (!v) return;
      const w = (v / r.base) * f.tw, s = spec.series[k];
      d.rect(x, cy - bh / 2, Math.max(0.5, w - (w > 3 ? 1 : 0)), bh, s.color);   // 1-unit gap between segments
      const label = pctText(v / r.base);
      font(ctx, Math.min(12, f.fs - 0.5), 600);
      if (bh >= 11 && ctx.measureText(label).width + 6 <= w) { ctx.fillStyle = onColor(s.color); d.text(label, x + w / 2, cy, 'center', 'ltr'); }
      d.hit(x, cy - bh / 2, w, bh, `${r.label} — ${s.label}: ${pctText(v / r.base)} (${v} / ${r.base})`);
      x += w;
    });
  });
}

// heatmap: same data as the stacked bar; each cell shaded by its share of the row
function heatmap(ctx, d, box, spec) {
  const cols = spec.series, k = Math.max(1, cols.length);
  const pre = rowFrame(ctx, box, spec.rows, 0, 0), cw = pre.tw / k;
  font(ctx, 12, 600);
  const heads = cols.map(c => wrap(ctx, c.label, cw - 8, 3)), headH = Math.max(...heads.map(h => h.length)) * 15 + 12;
  box = settle(box, headH + rowFrame(ctx, box, spec.rows, headH, 0).rowH * pre.n);
  const f = rowFrame(ctx, box, spec.rows, headH, 0);
  heads.forEach((h, j) => { font(ctx, 12, 600); ctx.fillStyle = C.soft; h.forEach((l, q) => d.text(l, f.tx + cw * j + cw / 2, box.y + headH - 8 - (h.length - 1 - q) * 15, 'center')); });
  spec.rows.forEach((r, i) => {
    const cy = rowLabel(ctx, d, box, f, r, i), y = f.y0 + i * f.rowH;
    r.values.forEach((v, j) => {
      const p = r.base ? v / r.base : 0, col = r.base ? heat(p, cols[j].neutral) : C.track;
      d.rect(f.tx + cw * j + 1, y + 1, cw - 2, f.rowH - 2, col);
      if (!r.base) return;
      ctx.fillStyle = onColor(col);
      const one = `${pctText(p)} (${v})`, fs = Math.min(12.5, f.fs);
      font(ctx, fs, 600);
      if (ctx.measureText(one).width + 8 <= cw) d.text(one, f.tx + cw * j + cw / 2, cy, 'center', 'ltr');
      else if (f.rowH >= 30) { d.text(pctText(p), f.tx + cw * j + cw / 2, cy - fs * 0.6, 'center', 'ltr'); font(ctx, fs - 1.5, 400); d.text(`(${v})`, f.tx + cw * j + cw / 2, cy + fs * 0.65, 'center', 'ltr'); }
      else d.text(pctText(p), f.tx + cw * j + cw / 2, cy, 'center', 'ltr');
      d.hit(f.tx + cw * j, y, cw, f.rowH, `${r.label} — ${cols[j].label}: ${pctText(p)} (${v} / ${r.base})`);
    });
  });
}

// hover lookup for the hit list returned by renderChart (logical coordinates)
export function hitAt(hits, x, y) {
  for (let i = hits.length - 1; i >= 0; i--) {
    const h = hits[i];
    if (h.arc) {
      const dx = x - h.cx, dy = y - h.cy, rr = Math.hypot(dx, dy);
      if (rr < h.r0 || rr > h.r1) continue;
      let a = Math.atan2(dy, dx); while (a < h.a0) a += Math.PI * 2;
      if (a <= h.a1) return h;
    } else if (x >= h.x && x <= h.x + h.w && y >= h.y && y <= h.y + h.h) return h;
  }
  return null;
}
