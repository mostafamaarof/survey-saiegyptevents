// Results visualizer -> PowerPoint deck (data only; pptx.js writes the file). Pure, no DOM: tested in Node.
// Input: the same chart specs the page renders (insights-specs.js chartSpec, built with the export filter text, so the
// "Hide identity filters in exports" option applies) plus the aggregates for the speaker notes.
// Written answers (text questions, "Other" texts, follow-up texts) are never put in a deck: not on slides, not in notes.
import { lab } from './insights-data.js';
import { CT } from './insights-specs.js';
import { heat, pctText } from './charts.js';
import { textOn } from './pptx.js';

export const MAX_ROWS = 15;               // rows per slide for 100% stacked bars and heatmap tables (more: split by row groups)
const NT = {
  en: { question: 'Question', questions: 'Questions', base: 'Base', counts: 'Answers (count, % of the base)', naIncluded: '“N/A / Not sure” answers are included in the base.',
    naExcluded: k => `“N/A / Not sure” excluded from the base: ${k}.`, multi: 'Several answers allowed: percentages can add up to more than 100%.',
    mean: 'mean rank', first: 'ranked 1st', defaultOrder: k => `Rankings left in the default order (not counted): ${k}.`, row: 'Row', filters: 'Filters',
    noData: 'No answers for the current filters.', part: (i, k) => `(${i}/${k})`, exported: 'Exported', perLabel: 'n per question after its label', charts: k => `${k} chart${k === 1 ? '' : 's'}`, noFilters: 'No filters: all completed responses.' },
  ar: { question: 'السؤال', questions: 'الأسئلة', base: 'الأساس', counts: 'الإجابات (العدد، والنسبة من الأساس)', naIncluded: 'إجابات «غير منطبق / غير متأكد» محسوبة ضمن الأساس.',
    naExcluded: k => `استُبعد من الأساس «غير منطبق / غير متأكد»: ${k}.`, multi: 'يُسمح بأكثر من إجابة: قد يتجاوز مجموع النسب 100%.',
    mean: 'متوسط الترتيب', first: 'في المرتبة الأولى', defaultOrder: k => `ترتيبات تُركت بالترتيب الافتراضي (غير محسوبة): ${k}.`, row: 'البند', filters: 'عوامل التصفية',
    noData: 'لا توجد إجابات وفق عوامل التصفية الحالية.', part: (i, k) => `(${i}/${k})`, exported: 'تاريخ التصدير', perLabel: 'عدد المجيبين لكل سؤال بعد عنوانه', charts: k => `عدد الرسوم: ${k}`, noFilters: 'دون تصفية: كل الإجابات المكتملة.' }
};

const chunks = (list, size) => { const n = Math.max(1, Math.ceil(list.length / size)), per = Math.ceil(list.length / n), out = []; for (let i = 0; i < list.length; i += per) out.push(list.slice(i, i + per)); return out.length ? out : [[]]; };

// speaker notes: full question text, base, counts and percentages, N/A handling — never any written answer
export function notesFor(entry, lang) {
  const L = o => lab(o, lang), W = NT[lang] || NT.en, { item, agg, spec } = entry, out = [];
  if (item.g) {
    out.push(`${W.questions}:`); item.g.members.forEach(m => out.push(`${m.num}. ${L(m.q.label)}`));
  } else out.push(`${item.m.num}. ${L(item.m.q.label)}`);
  if (spec.subtitle) out.push('', `${W.base}: ${spec.subtitle}`);
  const hasNeutral = item.g ? item.g.hasNeutral : item.m.hasNeutral;
  if (entry.excludeNeutral && hasNeutral) out.push(W.naExcluded(agg.excluded || 0)); else if (hasNeutral) out.push(W.naIncluded);
  out.push('', `${W.counts}:`);
  if (item.g) agg.rows.forEach(r => out.push(`${r.m.num} ${r.m.short[lang] || r.m.short.en} (n = ${r.agg.base}): ` +
    agg.columns.map(c => { const x = r.agg.rows.find(y => y.value === c.value) || { count: 0, pct: 0 }; return `${L(c.label)} ${x.count} (${pctText(x.pct)})`; }).join('; ')));
  else if (agg.kind === 'choice' || agg.kind === 'multi') { agg.rows.forEach(r => out.push(`• ${L(r.label)}: ${r.count} (${pctText(r.pct)})`)); if (agg.multi) out.push(W.multi); }
  else if (agg.kind === 'ranking') { agg.items.forEach(it => out.push(`• ${L(it.label)}: ${W.mean} ${it.mean ? it.mean.toFixed(2) : '—'}, ${W.first} ${it.first}, n = ${it.n}`)); if (agg.defaultOrder) out.push(W.defaultOrder(agg.defaultOrder)); }
  else if (agg.kind === 'matrix') agg.rows.forEach(r => out.push(`• ${L(r.label)} (n = ${r.base}): ` + agg.columns.map((c, j) => `${L(c.label)} ${r.counts[j]} (${pctText(r.base ? r.counts[j] / r.base : 0)})`).join('; ')));
  return out.join('\n');
}

// one chart spec -> one or more content slides (native charts / tables), or one picture slide
export function slidesFor(entry, o) {
  const { spec, type } = entry, lang = o.lang, W = NT[lang] || NT.en;
  const base = { kind: 'content', title: spec.title, sub: spec.subtitle, footer: spec.footer, notes: notesFor(entry, lang) };
  if (spec.empty) return [{ ...base, message: W.noData }];
  if (o.mode === 'picture') return [{ ...base, image: { png: entry.png, w: entry.pngW, h: entry.pngH, alt: spec.title } }];
  const t = spec.type;
  if (t === 'hbar' || t === 'bar') {
    const mean = type === 'mean', k = mean ? entry.agg.positions : 1;
    let bars = t === 'hbar' ? spec.bars : spec.categories.map(c => ({ label: c.label, frac: c.pct, text: `${pctText(c.pct)} (${c.count})`, color: c.color }));
    // chart strings: a Latin "n" so PowerPoint keeps Latin digits next to it in Arabic charts (see pptx.js)
    if (mean) bars = bars.map((b, i) => ({ ...b, text: entry.agg.items[i].mean ? `${entry.agg.items[i].mean.toFixed(2)} (n = ${entry.agg.items[i].n})` : '—' }));
    return [{ ...base, chart: { type: t === 'hbar' ? 'bar' : 'col', categories: bars.map(b => b.label), numFmt: mean ? '0.00' : '0%', axisFmt: mean ? '0' : '0%', min: 0, max: mean ? k : 1, majorUnit: mean ? 1 : 0.25, legend: 'none',
      series: [{ name: mean ? CT[lang].meanRank : '%', values: bars.map(b => (mean ? (b.frac ? +(b.frac * k).toFixed(4) : null) : +b.frac.toFixed(4))), color: bars[0] && bars[0].color, pointColors: bars.map(b => b.color), labels: bars.map(b => b.text) }] } }];
  }
  if (t === 'pie' || t === 'donut') {
    const c = spec.categories;
    return [{ ...base, chart: { type: t === 'pie' ? 'pie' : 'doughnut', categories: c.map(x => x.label), numFmt: '0', legend: 'side',
      series: [{ name: CT[lang].count, values: c.map(x => x.count), pointColors: c.map(x => x.color), labels: c.map(x => (x.count ? `${pctText(x.pct)} (${x.count})` : null)),
        labelColors: c.map(x => (t === 'donut' ? textOn(x.color) : '0A2540')) }] } }];   // pie labels sit outside the slice
  }
  if (t === 'table') {
    const parts = chunks(spec.table.rows, 16);
    return parts.map((rows, i) => ({ ...base, title: parts.length > 1 ? `${spec.title} ${W.part(i + 1, parts.length)}` : spec.title, table: { head: spec.table.head, rows: rows.map(r => r.map(String)), firstColFrac: spec.table.head.length > 3 ? 0.36 : 0.6 } }));
  }
  if (t === 'stacked' || t === 'heatmap') {
    const parts = chunks(spec.rows, MAX_ROWS);
    return parts.map((rows, i) => {
      const s = { ...base, title: parts.length > 1 ? `${spec.title} ${W.part(i + 1, parts.length)}` : spec.title };
      if (t === 'stacked') {        // a native chart has no "n" column: n goes after each row label
        if (entry.item.g) s.sub = String(spec.subtitle || '').replace(CT[lang].perQuestion, W.perLabel);
        s.chart = { type: 'stacked', categories: rows.map(r => `${r.label} (n = ${r.base})`), numFmt: '0', legend: 'top',
          series: spec.series.map((se, j) => ({ name: se.label, color: se.color, values: rows.map(r => r.values[j]),
            labels: rows.map(r => (r.base && r.values[j] / r.base >= 0.06 ? pctText(r.values[j] / r.base) : null)), labelColors: rows.map(() => textOn(se.color)) })) };
      } else {
        s.table = { heat: true, firstColFrac: 0.3, head: ['', ...spec.series.map(x => x.label), 'n'],
          rows: rows.map(r => [r.label, ...r.values.map(v => (r.base ? `${pctText(v / r.base)} (${v})` : '—')), String(r.base)]),
          fills: rows.map(r => [null, ...r.values.map((v, j) => (r.base ? heat(v / r.base, spec.series[j].neutral).replace('#', '') : 'EEF3F8')), null]),
          colors: rows.map(r => [null, ...r.values.map((v, j) => (r.base ? textOn(heat(v / r.base, spec.series[j].neutral)) : '5D7591')), '5D7591']) };
      }
      return s;
    });
  }
  return [{ ...base, message: W.noData }];
}

// whole deck: title slide + chart slides
// o: { lang, mode: 'chart'|'picture', surveyTitle, total (completed responses after filters), date, filters (export text) }
export function buildDeck(entries, o) {
  const lang = o.lang === 'ar' ? 'ar' : 'en', W = NT[lang], C = CT[lang];
  const slides = [{ kind: 'title', title: o.surveyTitle,
    lines: [`${C.n} = ${o.total} ${C.completed}`, `${W.exported}: ${o.date}`, o.filters || W.noFilters, W.charts(entries.length)],
    notes: [o.surveyTitle, `${C.n} = ${o.total} ${C.completed}`, o.filters || W.noFilters].join('\n') }];
  entries.forEach(e => slides.push(...slidesFor(e, { ...o, lang })));
  return { lang, title: o.surveyTitle, created: o.created, slides };
}
