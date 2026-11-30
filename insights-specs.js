// Results visualizer: aggregated data -> chart spec for charts.js (titles, subtitle with n and filters, colours, footer).
// Pure (no DOM). The chart language is independent of the admin UI language.
import { lab } from './insights-data.js';
import { C, CATEGORICAL, ramp, pctText } from './charts.js';

export const CT = {
  en: {
    n: 'n', answeredBase: 'respondents who answered', pctNote: 'percentages of respondents who answered',
    excluded: k => `${k} “N/A / Not sure” excluded from the base`, rankings: 'rankings',
    defaultOrder: k => `${k} left in the default order not counted`, completed: 'completed responses',
    perQuestion: 'n per question on the right', filters: 'Filters', language: 'Language', langs: { en: 'English', ar: 'Arabic' },
    submitted: 'Submitted', from: 'from', to: 'to', sai: 'SAI', contains: 'contains', subset: 'Filtered to a subset of respondents',
    multiNote: 'Several answers allowed: percentages can add up to more than 100%.',
    meanNote: 'Mean rank: 1 = ranked highest, so a shorter bar means a higher priority.',
    rank: k => `Rank ${k}`, respondents: 'respondents', noData: 'No answers for the current filters',
    comparison: k => `${k} questions with the same answer scale`, answer: 'Answer', count: 'Count', pct: '%', item: 'Item',
    meanRank: 'Mean rank', ranked1: 'Ranked 1st', question: 'Question', row: 'Row', otherNotCounted: '“Other” is averaged only over respondents who specified it.',
    orderSurvey: 'Questions in survey order', orderFirst: l => `Questions ordered by the share of “${l}”`
  },
  ar: {
    n: 'ن', answeredBase: 'من المجيبين عن السؤال', pctNote: 'النسب من المجيبين عن السؤال',
    excluded: k => `استُبعد ${k} «غير منطبق / غير متأكد» من الأساس`, rankings: 'ترتيبًا',
    defaultOrder: k => `لم يُحتسب ${k} تُرك بالترتيب الافتراضي`, completed: 'إجابة مكتملة',
    perQuestion: 'عدد المجيبين لكل سؤال على الجانب', filters: 'عوامل التصفية', language: 'اللغة', langs: { en: 'الإنجليزية', ar: 'العربية' },
    submitted: 'تاريخ الإرسال', from: 'من', to: 'إلى', sai: 'الجهاز', contains: 'يحتوي على', subset: 'مقصورة على مجموعة فرعية من المجيبين',
    multiNote: 'يُسمح بأكثر من إجابة: قد يتجاوز مجموع النسب 100%.',
    meanNote: 'متوسط الترتيب: 1 = الأعلى ترتيبًا، فالشريط الأقصر يعني أولوية أعلى.',
    rank: k => `المرتبة ${k}`, respondents: 'مجيبًا', noData: 'لا توجد إجابات وفق عوامل التصفية الحالية',
    comparison: k => `${k} أسئلة بمقياس الإجابة نفسه`, answer: 'الإجابة', count: 'العدد', pct: '٪', item: 'العنصر',
    meanRank: 'متوسط الترتيب', ranked1: 'في المرتبة الأولى', question: 'السؤال', row: 'البند', otherNotCounted: 'يُحسب متوسط «أخرى» فقط لمن حدّدها.',
    orderSurvey: 'الأسئلة بترتيب الاستبيان', orderFirst: l => `الأسئلة مرتبة حسب نسبة «${l}»`
  }
};

// "Filters: Language: Arabic · Submitted from 2026-11-01 to 2026-11-15 · …" (empty when no filter is active)
// opts.hideIdentity: filters that identify respondents (SAI, respondent text fields) are replaced by a generic phrase,
// so an exported slide never shows whose answers it is; date and language filters stay.
export function describeFilters(f, lang, model, opts = {}) {
  const W = CT[lang] || CT.en, parts = [];
  if (!f) return '';
  if (f.from || f.to) parts.push(`${W.submitted} ${f.from ? W.from + ' ' + f.from : ''}${f.from && f.to ? ' ' : ''}${f.to ? W.to + ' ' + f.to : ''}`);
  if (f.lang) parts.push(`${W.language}: ${W.langs[f.lang] || f.lang}`);
  const identity = !!(f.sai || (f.field && f.text && f.text.trim()));
  if (opts.hideIdentity) { if (identity) parts.push(W.subset); return parts.length ? `${W.filters}: ${parts.join(' · ')}` : ''; }
  if (f.sai) parts.push(`${W.sai}: ${f.sai}`);
  if (f.field && f.text && f.text.trim()) {
    const m = (model || []).find(x => x.id === f.field);
    parts.push(`${m ? m.short[lang] || m.short.en : f.field} ${W.contains} “${f.text.trim()}”`);
  }
  return parts.length ? `${W.filters}: ${parts.join(' · ')}` : '';
}

const fill = (tpl, vars) => String(tpl).replace(/\{(survey|n|date)\}/g, (_, k) => vars[k]);
export const defaultFooter = lang => `{survey} · ${(CT[lang] || CT.en).n} = {n} · {date}`;

function colours(options, ordinal, single) {
  const main = options.filter(o => !o.neutral && !o.other), r = ramp(main.length);
  let ci = 0;
  return options.map(o => (o.neutral ? C.neutral : o.other ? C.other : single ? C.blue : ordinal ? r[main.indexOf(o)] : CATEGORICAL[ci++ % CATEGORICAL.length]));
}

// item: { m } for a question or { g, rows } for a comparison group; agg from insights-data.
// o: { type, lang, inc: {title, question, n, footer}, footer (template or ''), surveyTitle, date, filters (text), ordinal, background, order }
export function chartSpec(item, agg, o) {
  const lang = o.lang === 'ar' ? 'ar' : 'en', W = CT[lang], L = x => lab(x, lang), inc = o.inc || {};
  const spec = { type: o.type, lang, nLabel: W.n, background: o.background === undefined ? '#ffffff' : o.background };
  const sub = [];
  let n = 0;
  if (item.g) {
    const g = item.g;
    n = o.total != null ? o.total : agg.answered;
    spec.title = W.comparison(g.members.length);
    const firstOpt = agg.columns.find(c => !c.neutral) || agg.columns[0];
    spec.question = o.order === 'first' && firstOpt ? W.orderFirst(L(firstOpt.label)) : W.orderSurvey;
    sub.push(`${W.n} = ${n} ${W.completed} · ${W.perQuestion}`);
    spec.series = agg.columns.map((c, i) => ({ label: L(c.label), neutral: c.neutral, color: colours(agg.columns, true, false)[i] }));
    spec.rows = agg.rows.map(r => ({
      label: `${r.m.num} ${r.m.short[lang] || r.m.short.en}`, tip: `${r.m.num}. ${r.m.label[lang] || r.m.label.en}`, base: r.agg.base,
      values: agg.columns.map(c => (r.agg.rows.find(x => x.value === c.value) || { count: 0 }).count)
    }));
    if (o.type === 'table') spec.table = { head: [W.question, ...spec.series.map(s => s.label), W.n], rows: spec.rows.map(r => [r.label, ...r.values.map(v => (r.base ? `${pctText(v / r.base)} (${v})` : '—')), r.base]) };
    if (!agg.answered) spec.empty = W.noData;
  } else {
    const m = item.m;
    const full = L(m.q.label), short = m.short[lang] || m.short.en;
    const lead = full.startsWith(short) && /^\s*[:：]/.test(full.slice(short.length));      // "Short title: rest of the question"
    if (lead) { spec.title = `${m.num} · ${short}`; spec.question = full.slice(short.length).replace(/^\s*[:：]\s*/, ''); }
    else if (full.length <= 120) spec.title = `${m.num} · ${full}`;                          // short enough to be the title itself
    else { spec.title = `${m.num} · ${short}`; spec.question = full; }
    if (m.kind === 'choice' || m.kind === 'multi') {
      n = agg.base;
      sub.push(`${W.n} = ${n} ${W.answeredBase}` + (agg.excluded ? ` · ${W.excluded(agg.excluded)}` : ''));
      let rows = agg.rows.slice();
      if (m.kind === 'multi') rows.sort((a, b) => (a.other || a.neutral) - (b.other || b.neutral) || b.count - a.count);
      const pie = o.type === 'pie' || o.type === 'donut';
      const cols = colours(rows, o.ordinal, !pie);
      spec.categories = rows.map((r, i) => ({ label: L(r.label), count: r.count, pct: r.pct, color: cols[i], tip: `${L(r.label)}: ${pctText(r.pct)} (${r.count} / ${n})` }));
      if (o.type === 'hbar') { spec.bars = spec.categories.map(c => ({ label: c.label, frac: c.pct, text: `${pctText(c.pct)} (${c.count})`, color: c.color, tip: c.tip })); }
      if (o.type === 'donut') spec.center = { value: n, label: W.respondents };
      if (o.type === 'table') spec.table = { head: [W.answer, W.count, W.pct], rows: spec.categories.map(c => [c.label, c.count, pctText(c.pct)]), bold: [0, 1, 1] };
      if (m.kind === 'multi') spec.note = W.multiNote;
    } else if (m.kind === 'ranking') {
      n = agg.base;
      sub.push(`${W.n} = ${n} ${W.rankings}` + (agg.defaultOrder ? ` · ${W.defaultOrder(agg.defaultOrder)}` : ''));
      const k = agg.positions, items = agg.items;
      if (o.type === 'mean') {
        spec.type = 'hbar';
        spec.bars = items.map(it => ({ label: L(it.label), frac: it.mean ? it.mean / k : 0, color: it.other ? C.other : C.blue,
          text: it.mean ? `${it.mean.toFixed(2)}  (${W.n} = ${it.n})` : '—', tip: `${L(it.label)}: ${W.meanRank} ${it.mean ? it.mean.toFixed(2) : '—'} · ${W.ranked1}: ${it.first} · ${W.n} = ${it.n}` }));
        spec.axis = [{ f: 0, label: '' }].concat(Array.from({ length: k }, (_, i) => ({ f: (i + 1) / k, label: String(i + 1) })).filter((t, i) => k <= 10 || i % 2 === 1 || i === k - 1));
        spec.note = W.meanNote + (items.some(it => it.other) ? ' ' + W.otherNotCounted : '');
      } else if (o.type === 'rankdist') {
        spec.type = 'stacked';
        const r = ramp(k);
        spec.series = Array.from({ length: k }, (_, i) => ({ label: W.rank(i + 1), color: r[i] }));
        spec.rows = items.map(it => ({ label: L(it.label), tip: L(it.label), base: it.n, values: it.dist }));
      } else {
        spec.table = { head: [W.item, W.meanRank, W.ranked1, W.n], rows: items.map(it => [L(it.label), it.mean ? it.mean.toFixed(2) : '—', it.first, it.n]) };
      }
    } else if (m.kind === 'matrix') {
      n = agg.answered;
      sub.push(`${W.n} = ${n} ${W.answeredBase}` + (agg.excluded ? ` · ${W.excluded(agg.excluded)}` : ''));
      const cols = colours(agg.columns, true, false);
      spec.series = agg.columns.map((c, i) => ({ label: L(c.label), neutral: c.neutral, color: cols[i] }));
      spec.rows = agg.rows.map(r => ({ label: L(r.label), tip: L(r.label), base: r.base, values: r.counts }));
      if (o.type === 'table') spec.table = { head: [W.row, ...spec.series.map(s => s.label), W.n], rows: spec.rows.map(r => [r.label, ...r.values.map(v => (r.base ? `${pctText(v / r.base)} (${v})` : '—')), r.base]) };
    }
    if (!n) spec.empty = W.noData;
  }
  if (!inc.title) delete spec.title;
  if (!inc.question) delete spec.question;
  if (!inc.n) sub.length = 0;
  if (o.filters) sub.push(o.filters);                       // the active filters are always stated
  if (sub.length) spec.subtitle = sub.join(' · ');
  if (inc.footer) spec.footer = fill(o.footer && o.footer.trim() ? o.footer : defaultFooter(lang), { survey: o.surveyTitle || '', n, date: o.date || '' });
  return spec;
}
