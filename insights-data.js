// Results visualizer: data layer (pure functions, no DOM). Used by /admin/insights.html and by the Node tests.
// Works on the response list of GET /api/admin/survey/:slug, aggregated in the browser: completed responses only.
// Percentage base = respondents who answered the question (optionally without "N/A / Not sure").
// Answer rules match the Excel export (results-export.js): an "Other" text or a follow-up text counts only when the box
// was shown for the answer given; a ranking left in the default order is left out of the ranking statistics.
import { planColumns } from './results-export.js';

export const lab = (o, lang) => (o == null ? '' : typeof o === 'string' ? o : (o[lang] || o.en || o.ar || ''));
const txt = v => (typeof v === 'string' ? v.trim() : '');
export const TEXT_TYPES = ['short_text', 'long_text', 'email', 'phone'];
const W = { yes: { en: 'Yes', ar: 'نعم' }, no: { en: 'No', ar: 'لا' }, other: { en: 'Other', ar: 'أخرى' } };

// "N/A", "Not applicable", "Not sure", "Don't know"… : shown in neutral grey and removable from the base.
const NEUTRAL_VALUE = /^(na|n_a|not_applicable|notapplicable|not_sure|unsure|dont_know|do_not_know|no_opinion|prefer_not_to_say|not_known)$/i;
const NEUTRAL_LABEL = /(^|\W)(n\/a|not applicable|not sure|don'?t know|do not know|no opinion|prefer not to say)(\W|$)/i;
export const isNeutral = o => !!o && !o.other && (NEUTRAL_VALUE.test(String(o.value)) || NEUTRAL_LABEL.test(lab(o.label, 'en')));

// Short title for a chart row / slide title: the part before the first colon ("Lease Term Assessment: To what extent…"),
// otherwise the label cut at a word boundary.
export function shortTitle(label, max = 72) {
  const s = String(label || '').replace(/\s+/g, ' ').trim();
  const c = s.search(/[:：]/);
  if (c >= 4 && c <= 90 && s.length - c > 12) return s.slice(0, c).trim();
  if (s.length <= max) return s;
  const cut = s.slice(0, max - 1), sp = s[max - 1] === ' ' ? cut.length : cut.lastIndexOf(' ');   // keep a word that ends exactly at the cut
  return (sp > max * 0.6 ? cut.slice(0, sp) : cut).replace(/[\s,;.:–-]+$/, '') + '…';
}

// One entry per question, numbered like the admin page and the Excel export (hidden questions included).
export function questionModel(def) {
  const en = planColumns(def, 'en'), ar = planColumns(def, 'ar');
  return en.map((e, i) => {
    const q = e.q;
    let options = null;
    if (q.type === 'yes_no') options = [{ value: 'yes', label: W.yes }, { value: 'no', label: W.no }];
    else if (q.type === 'single_choice' || q.type === 'multiple_choice') {
      options = (q.options || []).map(o => ({ value: o.value, label: o.label }));
      if (q.allow_other) options.push({ value: '__other__', label: W.other, other: true });
    } else if (q.type === 'matrix') options = (q.columns || []).map(o => ({ value: o.value, label: o.label }));
    if (options) options.forEach(o => { o.neutral = isNeutral(o); });
    const kind = TEXT_TYPES.includes(q.type) ? 'text' : q.type === 'multiple_choice' ? 'multi'
      : q.type === 'single_choice' || q.type === 'yes_no' ? 'choice' : q.type === 'ranking' ? 'ranking' : q.type === 'matrix' ? 'matrix' : 'other';
    return {
      id: q.id, q, num: e.num, n: e.n, si: e.si, kind, options,
      section: { en: e.section, ar: ar[i].section }, label: { en: lab(q.label, 'en'), ar: lab(q.label, 'ar') },
      short: { en: shortTitle(lab(q.label, 'en')), ar: shortTitle(lab(q.label, 'ar')) },
      hasNeutral: !!(options && options.some(o => o.neutral))
    };
  });
}

export const CHART_TYPES = {
  choice: ['hbar', 'bar', 'pie', 'donut', 'table'],
  multi: ['hbar', 'table'],
  ranking: ['mean', 'rankdist', 'table'],
  matrix: ['stacked', 'heatmap', 'table'],
  group: ['stacked', 'heatmap', 'table'],
  text: [], other: []
};
export const defaultChart = m => (m.kind === 'choice' ? (m.q.type === 'yes_no' ? 'donut' : 'hbar') : (CHART_TYPES[m.kind] || [])[0] || null);

// ── filters ──
export const saiOf = r => txt(r.sai_name) || txt(r.answers && r.answers.q_sai) || '';
const norm = s => String(s == null ? '' : Array.isArray(s) ? s.join(' ') : s).trim().toLowerCase().replace(/\s+/g, ' ');
// Date filter = submission date as a Cairo calendar day. completed_at (the first submission, migration 0005) when recorded;
// otherwise the last-save time, for responses submitted before submission times were recorded (see usesLastSave).
const CAIRO_DAY = new Intl.DateTimeFormat('en-CA', { timeZone: 'Africa/Cairo', year: 'numeric', month: '2-digit', day: '2-digit' });
const utcMs = s => { if (!s) return NaN; const x = String(s).trim().replace(' ', 'T'); return Date.parse(/Z$|[+-]\d\d:?\d\d$/.test(x) ? x : x + 'Z'); };
export function submittedDay(r) { const t = utcMs(r && (r.completed_at || r.updated_at)); return Number.isFinite(t) ? CAIRO_DAY.format(t) : ''; }
export const usesLastSave = r => !!(r && r.is_complete && !r.completed_at);
const dayOf = submittedDay;
// Free-text profile fields: short text questions of the first section ("Name of SAI", "UN organization(s) covered"…).
export const profileFields = model => model.filter(m => m.si === 0 && m.q.type === 'short_text');

// f: { from: 'YYYY-MM-DD', to, lang: 'en'|'ar', sai, field: question id, text }
export function filterResponses(responses, f = {}) {
  const needle = norm(f.text);
  return (responses || []).filter(r => r && r.is_complete
    && (!f.from || dayOf(r) >= f.from) && (!f.to || dayOf(r) <= f.to)
    && (!f.lang || r.lang === f.lang)
    && (!f.sai || norm(saiOf(r)) === norm(f.sai))
    && (!f.field || !needle || norm((r.answers || {})[f.field]).includes(needle)));
}
export const activeFilters = f => !!(f && (f.from || f.to || f.lang || f.sai || (f.field && txt(f.text))));
export function saiList(responses) {
  const seen = new Map();
  (responses || []).filter(r => r.is_complete).forEach(r => { const s = saiOf(r); if (s && !seen.has(norm(s))) seen.set(norm(s), s); });
  return [...seen.values()].sort((a, b) => a.localeCompare(b));
}

// ── aggregation ──
const answeredChoice = (m, v) => m.q.type === 'multiple_choice'
  ? Array.isArray(v) && v.some(x => x != null && x !== '')
  : m.q.type === 'yes_no' ? v === 'yes' || v === 'no' : v != null && v !== '';
const isDefaultOrder = (q, v) => Array.isArray(v) && v.length === (q.items || []).length && v.every((x, i) => q.items[i] && q.items[i].value === x);

// opts: { excludeNeutral }
export function aggregate(m, rs, opts = {}) {
  const A = r => r.answers || {};
  if (m.kind === 'choice' || m.kind === 'multi') {
    const multi = m.kind === 'multi', neutral = new Set(m.options.filter(o => o.neutral).map(o => o.value));
    const answered = rs.filter(r => answeredChoice(m, A(r)[m.id]));
    const picks = r => { const v = A(r)[m.id]; return multi ? v.filter(x => x != null && x !== '') : [v]; };
    const ex = opts.excludeNeutral && neutral.size;
    const base = ex ? answered.filter(r => picks(r).some(x => !neutral.has(x))) : answered;
    const rows = m.options.filter(o => !(ex && o.neutral)).map(o => {
      const count = base.filter(r => picks(r).indexOf(o.value) >= 0).length;
      return { value: o.value, label: o.label, neutral: o.neutral, other: !!o.other, count, pct: base.length ? count / base.length : 0 };
    });
    const others = answered.filter(r => picks(r).indexOf('__other__') >= 0).map(r => txt(A(r)[m.id + '__other'])).filter(Boolean);
    const fu = m.q.type === 'yes_no' && m.q.followup ? (m.q.followup_if || 'yes') : null;
    const followups = fu ? rs.filter(r => A(r)[m.id] === fu).map(r => txt(A(r)[m.id + '_followup'])).filter(Boolean) : [];
    return { kind: m.kind, multi, answered: answered.length, base: base.length, excluded: answered.length - base.length, rows, others, followups,
      followupLabel: fu ? m.q.followup.label : null, followupWhen: fu };
  }
  if (m.kind === 'ranking') {
    const items = m.q.items || [];
    const answered = rs.filter(r => Array.isArray(A(r)[m.id]) && A(r)[m.id].length);
    const real = answered.filter(r => !isDefaultOrder(m.q, A(r)[m.id]));
    const k = items.length;
    const stats = items.map(it => {
      const pool = it.is_other ? real.filter(r => txt(A(r)[m.id + '__other'])) : real;
      const pos = pool.map(r => A(r)[m.id].indexOf(it.value)).filter(p => p >= 0);
      const dist = Array(k).fill(0); pos.forEach(p => { if (p < k) dist[p]++; });
      return { value: it.value, label: it.label, other: !!it.is_other, n: pos.length, mean: pos.length ? pos.reduce((s, p) => s + p + 1, 0) / pos.length : null, first: dist[0], dist };
    }).sort((a, b) => (a.mean == null) - (b.mean == null) || a.mean - b.mean);
    const others = real.map(r => txt(A(r)[m.id + '__other'])).filter(Boolean);
    return { kind: 'ranking', answered: answered.length, base: real.length, defaultOrder: answered.length - real.length, positions: k, items: stats, others };
  }
  if (m.kind === 'matrix') {
    const cols = m.options.filter(o => !(opts.excludeNeutral && o.neutral));
    const cell = (r, row) => { const v = A(r)[m.id]; return v && typeof v === 'object' && !Array.isArray(v) ? v[row.value] : null; };
    const answered = rs.filter(r => (m.q.rows || []).some(row => cell(r, row) != null && cell(r, row) !== ''));
    const rows = (m.q.rows || []).map(row => {
      const vals = rs.map(r => cell(r, row)).filter(x => x != null && x !== '' && cols.some(c => c.value === x));
      return { value: row.value, label: row.label, base: vals.length, counts: cols.map(c => vals.filter(x => x === c.value).length) };
    });
    return { kind: 'matrix', answered: answered.length, base: answered.length, columns: cols, rows,
      excluded: opts.excludeNeutral ? (m.q.rows || []).reduce((s, row) => s + rs.filter(r => { const x = cell(r, row); return m.options.some(o => o.neutral && o.value === x); }).length, 0) : 0 };
  }
  if (m.kind === 'text') {
    const items = rs.map(r => ({ text: txt(A(r)[m.id]), lang: r.lang })).filter(x => x.text);
    return { kind: 'text', answered: items.length, base: items.length, items, keywords: keywords(items.map(x => x.text)) };
  }
  return { kind: m.kind, answered: 0, base: 0 };
}
export const hasData = (m, agg) => !!agg && agg.answered > 0;

// ── comparison view: questions that share an identical option set (values AND labels) ──
export function comparisonGroups(model) {
  const by = new Map();
  model.filter(m => m.kind === 'choice').forEach(m => {
    const sig = m.q.type + '|' + m.options.map(o => `${o.value}=${lab(o.label, 'en')}=${lab(o.label, 'ar')}`).join('|');
    if (!by.has(sig)) by.set(sig, []);
    by.get(sig).push(m);
  });
  return [...by.values()].filter(g => g.length >= 2).map((members, i) => ({
    id: 'g' + (i + 1), members, options: members[0].options, type: members[0].q.type, hasNeutral: members[0].hasNeutral
  }));
}
// rows of a group, ordered by survey order or by the share of the first (non-neutral) option
export function aggregateGroup(g, rs, opts = {}) {
  const rows = g.members.map(m => ({ m, agg: aggregate(m, rs, opts) }));
  if (opts.order === 'first') {
    const first = (g.options.find(o => !o.neutral) || g.options[0]).value;
    const share = r => (r.agg.rows.find(x => x.value === first) || { pct: 0 }).pct;
    rows.sort((a, b) => share(b) - share(a) || a.m.n - b.m.n);
  }
  const cols = g.options.filter(o => !(opts.excludeNeutral && o.neutral));
  return { rows, columns: cols, answered: Math.max(0, ...rows.map(r => r.agg.answered)) };
}

// ── keyword frequency (text answers; shown in the page only, never exported) ──
const STOP_EN = new Set(('a about above after again against all also am an and any are as at be because been before being below between both but by can could did do does doing done down during each else etc even every few for from further get got had has have having he her here hers him his how however i if in into is it its itself just less like made make many may me might more most much must my no nor not now of off on once one only or other others our ours out over own per rather same shall she should since so some such than that the their theirs them then there these they this those through thus to too under until up upon us use used using very via was we well were what when where whether which while who whom whose why will with within without would yes yet you your yours n/a na none').split(' '));
const STOP_AR = new Set(('في من على إلى الى عن مع هذا هذه ذلك تلك التي الذي الذين اللذين ان أن إن كان كانت يكون تكون لا ما لم لن هو هي هم نحن انا أنا كل بين عند أو او ثم قد كما حيث ضمن خلال بعد قبل حتى غير أي اي لدى لدي فيها فيه منها منه عليها عليه إلى بها به لها له و ف ب ل وفي ومن وعلى وأن والتي وهو وهي أيضا ايضا مثل بعض جميع اذا إذا هناك هنا').split(' '));
const AR_DIACRITICS = /[ً-ٰٟـ]/g;
export function keywords(texts, top = 30) {
  const freq = new Map();
  texts.forEach(t => {
    const seen = new Set();
    String(t).toLowerCase().replace(AR_DIACRITICS, '').replace(/[أإآ]/g, 'ا').split(/[^\p{L}\p{N}]+/u).forEach(w => {
      if (!w || w.length < 3 || /^\d+$/.test(w) || STOP_EN.has(w) || STOP_AR.has(w)) return;
      if (seen.has(w)) return;           // count answers that use the word, not repetitions inside one answer
      seen.add(w); freq.set(w, (freq.get(w) || 0) + 1);
    });
  });
  return [...freq.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).slice(0, top);
}
