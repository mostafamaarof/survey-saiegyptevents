// Survey results -> formatted Excel workbook (3 sheets): Responses, Summary, Questions.
// Pure function of (definition, responses); used by the admin page and by tests / offline scripts.
//
// Cell conventions (also explained in a legend on the Responses sheet):
//   (no answer)      a question the respondent left blank (optional, or not reached yet in a draft)
//   n/a              an extra text box that was NOT shown, because of the answer given
//                    (e.g. "Other — please specify" when Other was not chosen, a "If yes…" box when the answer was No)
//   (not specified)  the extra text box WAS shown but left empty (amber)
// Text typed into a box that was later hidden again (e.g. Other typed, then deselected) is not exported: it is not
// part of the answer the respondent submitted, exactly as in the respondent's own printable summary.
import { buildXlsx, colName, S } from './xlsx.js';

const T = {
  en: {
    responses: 'Responses', summary: 'Summary', questions: 'Questions',
    num: '#', respondent: 'Respondent', source: 'Source', status: 'Status', language: 'Language', updated: 'Last saved (UTC)', submitted: 'Submitted (UTC)', notRecorded: '(not recorded)',
    invitation: 'Invitation', link: 'General link', anonymous: 'Anonymous', completed: 'Completed', draft: 'Draft (not submitted)',
    en: 'English', ar: 'Arabic', info: 'Respondent', optional: 'optional', required: 'required', hidden: 'hidden',
    noAnswer: '(no answer)', na: 'n/a', notSpecified: '(not specified)', other: 'Other',
    otherSpecify: 'Other — please specify', askedIf: v => `asked only if the answer is “${v}”`, rankHead: 'order, 1 = highest',
    defaultOrder: '⚠ same as the default order (may not have been ranked)', otherNotSpecified: '(not specified)',
    exported: 'Exported', total: 'responses', completedN: 'completed', draftsN: 'drafts (not submitted)',
    legendTitle: 'How to read the cells:',
    legend: [['(no answer)', 'the question was left blank (optional question, or not reached yet in a draft)', S.none],
      ['n/a', 'the extra text box was not shown because of the answer given (e.g. “Other” was not chosen, or the answer was not the one that opens the box)', S.na],
      ['(not specified)', 'the extra text box was shown but left empty', S.unspecified],
      ['(not recorded)', 'submission time: the response was submitted before submission times were recorded; “Last saved” is the closest known time', S.none]],
    sumNote: c => `Based on the ${c} completed (submitted) response(s). Drafts are listed on the Responses sheet but not counted here.`,
    sumNoneNote: 'No completed responses yet. Drafts are listed on the Responses sheet.',
    answered: 'Answered', noAns: 'No answer', of: 'of', option: 'Answer', count: 'Count', pctAnswered: '% of those who answered',
    multiNote: 'Several answers allowed: percentages add up to more than 100%.',
    otherTexts: 'Texts given for “Other”', followTexts: n => `Texts given in the extra box: ${n}`,
    item: 'Item', avgRank: 'Average rank (1 = highest)', firstPlace: 'Ranked 1st', rankedBy: 'Ranked by',
    rankDefault: (d, n) => `${d} of ${n} ranking(s) are identical to the default order and were left out of the averages (they may not have been ranked).`,
    otherRankNote: '“Other” is averaged only over respondents who specified it.',
    textAnswers: n => `${n} written answer(s) — see the Responses sheet.`, row: 'Row',
    qNum: 'Q#', section: 'Section', qEn: 'Question (English)', qAr: 'Question (Arabic)', type: 'Type', req: 'Required?', hid: 'Hidden?',
    choices: 'Answer options / items / rows', otherCol: '“Other” text box', followCol: 'Conditional text box', colsCol: 'Column(s) on the Responses sheet',
    yes: 'Yes', no: 'No',
    types: { short_text: 'Short text', long_text: 'Long text', email: 'Email', phone: 'Phone', single_choice: 'Single choice', multiple_choice: 'Multiple choice', ranking: 'Ranking', yes_no: 'Yes / No', matrix: 'Grid (matrix)' },
    shownWhen: v => `shown when the answer is “${v}”`, shownOther: 'shown when “Other” is chosen', shownOtherRank: 'next to the “Other” item'
  },
  ar: {
    responses: 'الإجابات', summary: 'الملخص', questions: 'الأسئلة',
    num: '#', respondent: 'المجيب', source: 'المصدر', status: 'الحالة', language: 'اللغة', updated: 'آخر حفظ (UTC)', submitted: 'وقت الإرسال (UTC)', notRecorded: '(غير مسجَّل)',
    invitation: 'دعوة', link: 'رابط عام', anonymous: 'مجهول', completed: 'مكتمل', draft: 'مسودة (لم تُرسل)',
    en: 'الإنجليزية', ar: 'العربية', info: 'المجيب', optional: 'اختياري', required: 'إلزامي', hidden: 'مخفي',
    noAnswer: '(لا إجابة)', na: 'لا ينطبق', notSpecified: '(لم يُحدَّد)', other: 'أخرى',
    otherSpecify: 'أخرى — يرجى التحديد', askedIf: v => `يُطرح فقط إذا كانت الإجابة «${v}»`, rankHead: 'الترتيب، ١ = الأعلى',
    defaultOrder: '⚠ مطابق للترتيب الافتراضي (ربما لم يُرتَّب)', otherNotSpecified: '(لم يُحدَّد)',
    exported: 'تاريخ التصدير', total: 'إجابة', completedN: 'مكتملة', draftsN: 'مسودات (لم تُرسل)',
    legendTitle: 'دليل قراءة الخلايا:',
    legend: [['(لا إجابة)', 'تُرك السؤال دون إجابة (سؤال اختياري، أو لم يُصل إليه بعد في المسودة)', S.none],
      ['لا ينطبق', 'لم يظهر مربع النص الإضافي بسبب الإجابة المختارة (مثلًا لم يُختر «أخرى»)', S.na],
      ['(لم يُحدَّد)', 'ظهر مربع النص الإضافي لكنه تُرك فارغًا', S.unspecified],
      ['(غير مسجَّل)', 'وقت الإرسال: أُرسلت الإجابة قبل بدء تسجيل أوقات الإرسال؛ «آخر حفظ» هو أقرب وقت معروف', S.none]],
    sumNote: c => `مبني على ${c} إجابة مكتملة (مُرسلة). المسودات مدرجة في ورقة الإجابات ولا تُحتسب هنا.`,
    sumNoneNote: 'لا توجد إجابات مكتملة بعد. المسودات مدرجة في ورقة الإجابات.',
    answered: 'أجاب', noAns: 'لا إجابة', of: 'من', option: 'الإجابة', count: 'العدد', pctAnswered: '٪ ممن أجابوا',
    multiNote: 'يُسمح بأكثر من إجابة: مجموع النسب يتجاوز ١٠٠٪.',
    otherTexts: 'النصوص المكتوبة في «أخرى»', followTexts: n => `النصوص المكتوبة في المربع الإضافي: ${n}`,
    item: 'العنصر', avgRank: 'متوسط الترتيب (١ = الأعلى)', firstPlace: 'في المرتبة الأولى', rankedBy: 'عدد من رتّبوا',
    rankDefault: (d, n) => `${d} من ${n} ترتيب مطابق للترتيب الافتراضي واستُبعد من المتوسطات (ربما لم يُرتَّب).`,
    otherRankNote: 'يُحسب متوسط «أخرى» فقط لمن حدّدها.',
    textAnswers: n => `${n} إجابة نصية — انظر ورقة الإجابات.`, row: 'البند',
    qNum: 'رقم', section: 'القسم', qEn: 'السؤال (إنجليزي)', qAr: 'السؤال (عربي)', type: 'النوع', req: 'إلزامي؟', hid: 'مخفي؟',
    choices: 'الخيارات / العناصر / البنود', otherCol: 'مربع «أخرى»', followCol: 'مربع النص المشروط', colsCol: 'الأعمدة في ورقة الإجابات',
    yes: 'نعم', no: 'لا',
    types: { short_text: 'نص قصير', long_text: 'نص طويل', email: 'بريد إلكتروني', phone: 'هاتف', single_choice: 'اختيار واحد', multiple_choice: 'اختيار متعدد', ranking: 'ترتيب', yes_no: 'نعم / لا', matrix: 'جدول (مصفوفة)' },
    shownWhen: v => `يظهر عندما تكون الإجابة «${v}»`, shownOther: 'يظهر عند اختيار «أخرى»', shownOtherRank: 'بجانب عنصر «أخرى»'
  }
};

const lab = (o, lang) => (o == null ? '' : typeof o === 'string' ? o : (o[lang] || o.en || o.ar || ''));
const txt = v => (typeof v === 'string' ? v.trim() : '');
const TEXT_TYPES = ['short_text', 'long_text', 'email', 'phone'];

// Every question with its admin number (hidden ones included, as on the dashboard and in the CSV) and the columns it owns.
export function planColumns(def, lang = 'en') {
  const W = T[lang] || T.en, out = [];
  let n = 0;
  ((def && def.sections) || []).forEach((s, si) => ((s && s.questions) || []).forEach(q => {
    n++;
    const num = 'Q' + n, label = lab(q.label, lang), cols = [];
    const tag = (q.hidden ? ` [${W.hidden}]` : '') + (q.required ? '' : ` (${W.optional})`);
    if (q.type === 'matrix') (q.rows || []).forEach(r => cols.push({ kind: 'matrix', row: r, head: `${num}. ${label}${tag}\n— ${lab(r.label, lang)}` }));
    else cols.push({ kind: 'main', head: `${num}. ${label}${tag}` + (q.type === 'ranking' ? `\n(${W.rankHead})` : '') });
    const otherItem = q.type === 'ranking' ? (q.items || []).find(it => it.is_other) : null;
    if ((['single_choice', 'multiple_choice'].includes(q.type) && q.allow_other) || otherItem)
      cols.push({ kind: 'other', otherItem, head: `${num}. ${W.otherSpecify}` });
    if (q.type === 'yes_no' && q.followup) {
      const when = q.followup_if || 'yes';
      cols.push({ kind: 'followup', when, head: `${num}. ${lab(q.followup.label, lang)}
(${W.askedIf(W[when])})` });
    }
    out.push({ q, num, n, label, si, section: lab(s.title, lang), cols });
  }));
  return out;
}

const isDefaultOrder = (q, v) => Array.isArray(v) && v.length === (q.items || []).length && v.every((x, i) => q.items[i] && q.items[i].value === x);
const optLabel = (list, value, lang) => { const o = (list || []).find(x => x.value === value); return o ? lab(o.label, lang) : String(value); };

// The value of one column for one response: { v, s }.
export function cellFor(entry, col, answers, lang = 'en') {
  const W = T[lang] || T.en, q = entry.q, a = answers || {}, v = a[q.id], other = txt(a[q.id + '__other']);
  const none = { v: W.noAnswer, s: S.none }, na = { v: W.na, s: S.na }, unspec = { v: W.notSpecified, s: S.unspecified };
  if (col.kind === 'matrix') {
    const m = v && typeof v === 'object' && !Array.isArray(v) ? v : {};
    return m[col.row.value] != null && m[col.row.value] !== '' ? { v: optLabel(q.columns, m[col.row.value], lang), s: S.body } : none;
  }
  if (col.kind === 'main') {
    switch (q.type) {
      case 'single_choice':
        if (v == null || v === '') return none;
        return { v: v === '__other__' ? W.other : optLabel(q.options, v, lang), s: S.body };
      case 'multiple_choice': {
        const arr = Array.isArray(v) ? v.filter(x => x !== '' && x != null) : [];
        return arr.length ? { v: arr.map(x => '• ' + (x === '__other__' ? W.other : optLabel(q.options, x, lang))).join('\n'), s: S.body } : none;
      }
      case 'ranking': {
        const arr = Array.isArray(v) ? v : [];
        if (!arr.length) return none;
        const lines = arr.map((x, i) => {
          const it = (q.items || []).find(y => y.value === x);
          let t = it ? lab(it.label, lang) : String(x);
          if (it && it.is_other) t += other ? `: ${other}` : ` — ${W.otherNotSpecified}`;
          return `${i + 1}. ${t}`;
        });
        const dflt = isDefaultOrder(q, arr);
        if (dflt) lines.push(W.defaultOrder);
        return { v: lines.join('\n'), s: dflt ? S.warn : S.body };
      }
      case 'yes_no':
        return v === 'yes' || v === 'no' ? { v: W[v], s: S.body } : none;
      default:
        return typeof v === 'string' && v.trim() !== '' ? { v: v.trim(), s: S.body } : none;
    }
  }
  if (col.kind === 'other') {
    if (q.type === 'ranking') {
      const arr = Array.isArray(v) ? v : [];
      if (!arr.length || !col.otherItem || arr.indexOf(col.otherItem.value) < 0) return na;
      return other ? { v: other, s: S.body } : { v: W.notSpecified, s: S.none };   // always listed in a ranking: empty = nothing to add
    }
    const chosen = q.type === 'single_choice' ? v === '__other__' : Array.isArray(v) && v.indexOf('__other__') >= 0;
    if (!chosen) return na;
    return other ? { v: other, s: S.body } : unspec;
  }
  if (col.kind === 'followup') {
    if (v !== col.when) return na;
    const fu = txt(a[q.id + '_followup']);
    return fu ? { v: fu, s: S.body } : unspec;
  }
  return { v: '' };
}

// Explicit row heights: Excel does not reliably auto-fit wrapped text in generated files, and never for merged cells.
// Estimated from the text length and the width of the cell (the whole span for the first cell of a merge), capped at 409 pt.
const HEADER_STYLES = new Set([S.head, S.subhead, S.section, S.bold, S.numBold]);
function fitHeights(rows, colW, merges, fromRow = 0, minimum = {}) {
  const span = {};
  (merges || []).forEach(m => {
    const r = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (!r || r[2] !== r[4]) return;
    const ci = s => s.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    span[`${+r[2] - 1}:${ci(r[1])}`] = [ci(r[1]), ci(r[3])];
  });
  const heights = {};
  for (let ri = fromRow; ri < rows.length; ri++) {
    let lines = 1, wrapped = false;
    (rows[ri] || []).forEach((c, k) => {
      if (!c || typeof c.v !== 'string' || !c.v || c.s === S.title) return;
      const sp = span[`${ri}:${k}`], w = sp ? colW.slice(sp[0], sp[1] + 1).reduce((a, b) => a + (b || 12), 0) : (colW[k] || 12);
      const per = Math.max(4, Math.floor(w * (HEADER_STYLES.has(c.s) ? 0.98 : 1.1)));
      const n = c.v.split(/\r?\n/).reduce((t, part) => t + Math.max(1, Math.ceil(part.length / per)), 0);
      if (n > 1) wrapped = true;
      lines = Math.max(lines, n);
    });
    if (wrapped || minimum[ri]) heights[ri] = Math.min(409, Math.max(minimum[ri] || 15, Math.ceil(lines * 14.6 + 6)));
  }
  return heights;
}

function fmtDate(s) { return s ? String(s).replace('T', ' ').replace(/(\.\d+)?Z?$/, '').slice(0, 16) : ''; }

// opts: { lang: 'en'|'ar', title, slug, exportedAt: ISO string }
export function buildResultsSheets(def, responses, opts = {}) {
  const lang = opts.lang === 'ar' ? 'ar' : 'en', W = T[lang], rtl = lang === 'ar';
  const plan = planColumns(def, lang);
  const title = opts.title || lab(def && def.title, lang) || opts.slug || 'Survey';
  const all = (responses || []).slice().sort((a, b) => (b.is_complete - a.is_complete) || String(a.updated_at || '').localeCompare(String(b.updated_at || '')));
  const done = all.filter(r => r.is_complete);
  const when = fmtDate(opts.exportedAt || new Date().toISOString()) + ' UTC';

  // ════ Responses ════
  const META = [W.num, W.respondent, W.source, W.status, W.language, W.updated, W.submitted], metaW = [5, 30, 22, 21, 11, 17, 17];
  const cols = []; plan.forEach(e => e.cols.forEach(c => cols.push({ e, c })));
  const width = META.length + cols.length, last = colName(width - 1);
  const rows = [], merges = [];
  rows.push([{ v: `${title} — ${W.responses}`, s: S.title }]);
  rows.push([{ v: `${W.exported}: ${when} · ${all.length} ${W.total} (${done.length} ${W.completedN}, ${all.length - done.length} ${W.draftsN})`, s: S.note }]);
  merges.push(`A1:${colName(Math.min(width, 12) - 1)}1`, `A2:${colName(Math.min(width, 12) - 1)}2`);
  // legend: one row per convention (sample cell in B, explanation merged over C..H)
  rows.push([{ v: W.legendTitle, s: S.note }]); merges.push('A3:F3');
  W.legend.forEach(([k, d, st]) => { rows.push([null, { v: k, s: st }, { v: d, s: S.note }]); merges.push(`C${rows.length}:K${rows.length}`); });
  const BAND = rows.length + 1, HEAD = BAND + 1;            // 1-based row numbers of the section band and the column headers
  const band = META.map(() => ({ v: '', s: S.section })); band[0] = { v: W.info, s: S.section };
  merges.push(`A${BAND}:${colName(META.length - 1)}${BAND}`);
  let ci = META.length;
  plan.forEach(e => {
    if (!e.cols.length) return;
    const start = ci;
    e.cols.forEach(() => band.push({ v: '', s: S.section }));
    ci += e.cols.length;
    if (e === plan.find(x => x.si === e.si)) {     // first question of its section: label the band
      const secEnd = start + plan.filter(x => x.si === e.si).reduce((k, x) => k + x.cols.length, 0) - 1;
      band[start] = { v: e.section, s: S.section };
      if (secEnd > start) merges.push(`${colName(start)}${BAND}:${colName(secEnd)}${BAND}`);
    }
  });
  rows.push(band);
  rows.push(META.map(h => ({ v: h, s: S.head })).concat(cols.map(({ c }) => ({ v: c.head, s: c.kind === 'main' || c.kind === 'matrix' ? S.head : S.subhead }))));
  all.forEach((r, i) => {
    const src = r.invitation_id ? W.invitation : r.link_id ? `${W.link}${r.link_label ? ' · ' + r.link_label : ''}` : '';
    const row = [{ v: i + 1, s: S.num }, { v: r.sai_name || W.anonymous, s: r.sai_name ? S.bold : S.none }, { v: src, s: S.body },
      { v: r.is_complete ? W.completed : W.draft, s: r.is_complete ? S.body : S.warn }, { v: W[r.lang === 'ar' ? 'ar' : 'en'], s: S.body },
      { v: fmtDate(r.updated_at), s: S.body },
      // submission time (first completion); drafts have none; older completed responses were never given one
      r.completed_at ? { v: fmtDate(r.completed_at), s: S.body } : r.is_complete ? { v: W.notRecorded, s: S.none } : { v: '—', s: S.none }];
    cols.forEach(({ e, c }) => row.push(cellFor(e, c, r.answers, lang)));
    rows.push(row);
  });
  const colW = metaW.concat(cols.map(({ e, c }) => c.kind === 'main' && TEXT_TYPES.includes(e.q.type) && e.q.type === 'long_text' ? 48
    : c.kind === 'main' && ['multiple_choice', 'ranking'].includes(e.q.type) ? 40 : c.kind === 'main' ? 30 : 32));
  const heights = fitHeights(rows, colW, merges, HEAD - 1, { [HEAD - 1]: 45 });
  const respSheet = { name: W.responses, rows, cols: colW, merges, rtl, freeze: { row: HEAD, col: 2 }, heights,
    autoFilter: all.length ? `A${HEAD}:${last}${HEAD + all.length}` : undefined };

  // ════ Summary (completed responses only) ════
  const sr = [], sm = [];
  sr.push([{ v: `${title} — ${W.summary}`, s: S.title }]); sm.push('A1:F1');
  sr.push([{ v: done.length ? W.sumNote(done.length) : W.sumNoneNote, s: S.note }]); sm.push('A2:F2');
  const N = done.length;
  const pct = (k, d) => ({ v: d ? k / d : 0, s: S.pct });
  plan.forEach(e => {
    const q = e.q;
    sr.push([]);
    const r0 = sr.length + 1;
    sr.push([{ v: `${e.num}. ${e.label}` + (q.hidden ? ` [${W.hidden}]` : '') + (q.required ? '' : ` (${W.optional})`), s: S.section }, { v: '', s: S.section }, { v: '', s: S.section }, { v: '', s: S.section }]);
    sm.push(`A${r0}:D${r0}`);
    if (!N) return;
    const answeredBy = done.filter(r => cellFor(e, e.cols[0], r.answers, lang).s !== S.none || (q.type === 'matrix' && e.cols.some(c => cellFor(e, c, r.answers, lang).s !== S.none)));
    const A = answeredBy.length;
    sr.push([{ v: `${W.answered}: ${A} ${W.of} ${N}` + (N - A ? ` · ${W.noAns}: ${N - A}` : ''), s: S.note }]);
    const a = r => r.answers || {};
    if (q.type === 'single_choice' || q.type === 'multiple_choice' || q.type === 'yes_no') {
      const opts = q.type === 'yes_no' ? [{ value: 'yes', label: W.yes }, { value: 'no', label: W.no }] : (q.options || []).slice();
      if (q.allow_other && q.type !== 'yes_no') opts.push({ value: '__other__', label: W.other });
      sr.push([{ v: W.option, s: S.head }, { v: W.count, s: S.head }, { v: W.pctAnswered, s: S.head }]);
      opts.forEach(o => {
        const k = answeredBy.filter(r => { const v = a(r)[q.id]; return Array.isArray(v) ? v.indexOf(o.value) >= 0 : v === o.value; }).length;
        sr.push([{ v: typeof o.label === 'string' ? o.label : lab(o.label, lang), s: S.body }, { v: k, s: S.num }, pct(k, A)]);
      });
      if (q.type === 'multiple_choice') sr.push([{ v: W.multiNote, s: S.note }]);
      const textCol = e.cols.find(c => c.kind === 'other' || c.kind === 'followup');
      if (textCol) {
        const texts = done.map(r => cellFor(e, textCol, r.answers, lang)).filter(c => c.s === S.body).map(c => c.v);
        sr.push([{ v: textCol.kind === 'other' ? `${W.otherTexts}: ${texts.length}` : W.followTexts(texts.length), s: S.bold }]);
        texts.forEach(t => sr.push([{ v: '• ' + t, s: S.body }]));
      }
    } else if (q.type === 'ranking') {
      const items = q.items || [];
      const real = answeredBy.filter(r => !isDefaultOrder(q, a(r)[q.id]));
      sr.push([{ v: W.item, s: S.head }, { v: W.avgRank, s: S.head }, { v: W.firstPlace, s: S.head }, { v: W.rankedBy, s: S.head }]);
      items.map(it => {
        const pool = it.is_other ? real.filter(r => txt(a(r)[q.id + '__other'])) : real;
        const pos = pool.map(r => a(r)[q.id].indexOf(it.value)).filter(p => p >= 0);
        const avg = pos.length ? pos.reduce((x, y) => x + y + 1, 0) / pos.length : null;
        return { it, avg, first: pos.filter(p => p === 0).length, n: pos.length };
      }).sort((x, y) => (x.avg == null) - (y.avg == null) || x.avg - y.avg).forEach(o =>
        sr.push([{ v: lab(o.it.label, lang), s: S.body }, o.avg == null ? { v: '—', s: S.na } : { v: Math.round(o.avg * 100) / 100, s: S.numBold }, { v: o.first, s: S.num }, { v: o.n, s: S.num }]));
      const d = A - real.length;
      if (d) sr.push([{ v: W.rankDefault(d, A), s: S.warn }]);
      if (items.some(it => it.is_other)) sr.push([{ v: W.otherRankNote, s: S.note }]);
    } else if (q.type === 'matrix') {
      const columns = q.columns || [];
      sr.push([{ v: W.row, s: S.head }].concat(columns.map(c => ({ v: lab(c.label, lang), s: S.head }))).concat([{ v: W.answered, s: S.head }]));
      (q.rows || []).forEach(rw => {
        const vals = done.map(r => { const m = a(r)[q.id]; return m && typeof m === 'object' ? m[rw.value] : null; }).filter(x => x != null && x !== '');
        sr.push([{ v: lab(rw.label, lang), s: S.body }].concat(columns.map(c => ({ v: vals.filter(x => x === c.value).length, s: S.num }))).concat([{ v: vals.length, s: S.numBold }]));
      });
    } else {
      sr.push([{ v: W.textAnswers(A), s: S.note }]);
    }
  });
  const maxMatrix = Math.max(0, ...plan.filter(e => e.q.type === 'matrix').map(e => (e.q.columns || []).length + 1));
  const sumCols = [62, 16, 18, 14].concat(Array(Math.max(0, maxMatrix - 3)).fill(16));
  const sumSheet = { name: W.summary, rows: sr, merges: sm, rtl, cols: sumCols, heights: fitHeights(sr, sumCols, sm, 1) };

  // ════ Questions (codebook) ════
  const qr = [[{ v: `${title} — ${W.questions}`, s: S.title }], []];
  qr.push([W.qNum, W.section, W.qEn, W.qAr, W.type, W.req, W.hid, W.choices, W.otherCol, W.followCol, W.colsCol].map(h => ({ v: h, s: S.head })));
  let colIdx = META.length;
  plan.forEach(e => {
    const q = e.q, L = o => lab(o, lang);
    const lists = q.type === 'matrix'
      ? `${(q.rows || []).map(r => '• ' + L(r.label)).join('\n')}\n—\n${(q.columns || []).map(c => '○ ' + L(c.label)).join('\n')}`
      : (q.options || q.items || []).map(o => '• ' + L(o.label)).join('\n') || (q.type === 'yes_no' ? `• ${W.yes}\n• ${W.no}` : '');
    const otherCol = e.cols.find(c => c.kind === 'other'), fuCol = e.cols.find(c => c.kind === 'followup');
    const first = colName(colIdx), lastC = colName(colIdx + e.cols.length - 1); colIdx += e.cols.length;
    qr.push([{ v: e.num, s: S.numBold }, { v: e.section, s: S.body }, { v: q.label && q.label.en || '', s: S.body }, { v: q.label && q.label.ar || '', s: S.body },
      { v: W.types[q.type] || q.type, s: S.body }, { v: q.required ? W.yes : W.no, s: S.num }, { v: q.hidden ? W.yes : '', s: S.num },
      { v: lists, s: S.body }, { v: otherCol ? (q.type === 'ranking' ? W.shownOtherRank : W.shownOther) : '', s: S.body },
      { v: fuCol ? `${W.shownWhen(W[fuCol.when])}: ${L(q.followup.label)}` : '', s: S.body }, { v: first === lastC ? first : `${first}–${lastC}`, s: S.num }]);
  });
  const qCols = [6, 24, 46, 46, 15, 10, 9, 44, 22, 36, 14];
  const qSheet = { name: W.questions, rows: qr, merges: ['A1:H1'], rtl, freeze: { row: 3, col: 1 }, cols: qCols, heights: fitHeights(qr, qCols, ['A1:H1'], 2) };

  return [respSheet, sumSheet, qSheet];
}

export function buildResultsXlsx(def, responses, opts = {}) {
  const sheets = buildResultsSheets(def, responses, opts);
  return buildXlsx(sheets, { title: (opts.title || lab(def && def.title, opts.lang || 'en') || 'Survey') + ' — results', created: (opts.exportedAt || new Date().toISOString()).replace(/\.\d+Z$/, 'Z') });
}
