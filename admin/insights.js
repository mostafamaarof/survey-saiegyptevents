// Results visualizer (admin only). Completed responses of one survey as charts; PNG / clipboard / ZIP export; present mode.
// Data: GET /api/admin/survey/:slug (the admin page's own endpoint), aggregated in the browser. Read-only: this page never
// writes anything. The admin token stays in sessionStorage (shared with the admin page), is sent only as a Bearer header,
// and is never put in a URL, a log line or an export.
import { questionModel, CHART_TYPES, defaultChart, filterResponses, activeFilters, saiList, profileFields, aggregate, comparisonGroups, aggregateGroup, lab, usesLastSave } from '/insights-data.js';
import { chartSpec, describeFilters } from '/insights-specs.js';   // the PowerPoint modules are loaded on demand
import { renderChart, naturalHeight, fontsReady, hitAt, LOGICAL_W } from '/charts.js';
import { zip } from '/xlsx.js';

// ── API host: primary first, then the fallbacks (same rule as the admin page and the survey pages) ──
const API_LIST = [window.SURVEY_API].concat(window.SURVEY_API_FALLBACKS || []).map(h => String(h || '').replace(/\/+$/, '')).filter((h, i, a) => h && a.indexOf(h) === i);
let API = API_LIST[0] || '';
async function pickHost(from = 0) {
  for (let i = from; i < API_LIST.length; i++) {
    const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 6000);
    try { const r = await fetch(API_LIST[i] + '/', { headers: { Accept: 'application/json' }, signal: ctl.signal }); clearTimeout(t); if (r.ok) { API = API_LIST[i]; return true; } }
    catch { clearTimeout(t); }
  }
  return false;
}
const TOKEN_KEY = 'scei_admin_token';
let TOKEN = '';
try { TOKEN = sessionStorage.getItem(TOKEN_KEY) || ''; } catch {}
class ApiError extends Error { constructor(status, network) { super('api ' + status); this.status = status; this.network = network; } }
async function api(path) {
  const once = async () => {
    const r = await fetch(API + path, { headers: { Authorization: 'Bearer ' + TOKEN, Accept: 'application/json' }, cache: 'no-store' });
    const j = await r.json().catch(() => null);
    if (!r.ok) throw new ApiError(r.status, false);
    return j;
  };
  try { return await once(); }
  catch (e) {
    if (e instanceof ApiError || API_LIST.length < 2) throw e.status ? e : new ApiError(0, true);
    const prev = API;                       // network failure: try the other configured hosts once
    for (const h of API_LIST.filter(x => x !== prev)) { API = h; try { return await once(); } catch (e2) { if (e2 instanceof ApiError) throw e2; } }
    API = prev; throw new ApiError(0, true);
  }
}

// ── per-viewer preferences (never the token) ──
const PREF_KEY = 'sv_insights_prefs';
const prefs = Object.assign({ ui: 'en', chart: 'en', auto: false,
  exp: { preset: '1920x1080', cw: 1600, ch: 900, ratio: 2, bg: 'white', inc: { title: true, question: true, n: true, footer: true }, footer: '', hideId: true } },
  (() => { try { return JSON.parse(localStorage.getItem(PREF_KEY) || '{}'); } catch { return {}; } })());
const savePrefs = () => { try { localStorage.setItem(PREF_KEY, JSON.stringify(prefs)); } catch {} };

// ── UI text ──
const U = {
  en: {
    title: 'Results visualizer', back: '← Survey admin', signOut: 'Sign out', signIn: 'Sign in', tokenPh: 'Admin token',
    loginHint: 'Use the same admin token as the survey admin page.', loginErr: 'That token was not accepted.', netErr: 'Cannot reach the server. Try again in a moment.',
    pick: 'Choose a survey', completed: 'completed', nAll: k => `n = ${k} completed responses`, nFiltered: (k, t) => `n = ${k} of ${t} completed responses (filtered)`,
    updated: 'Updated', refresh: 'Refresh', auto: 'Auto-refresh every 60 s', chartLang: 'Chart language', uiToggle: 'العربية',
    pptx: 'Export PowerPoint (.pptx)', pptMode: 'PowerPoint', pptCharts: 'Editable charts', pptPictures: 'Pictures',
    pptxDone: k => `PowerPoint deck downloaded (${k} slides)`,
    present: 'Present', zip: 'Export selected as PNG (ZIP)', selAll: 'Select all', selNone: 'Clear selection', selected: k => `${k} selected`,
    filters: 'Filters', from: 'Submitted from', to: 'Submitted to', lang: 'Language of submission', all: 'All', en: 'English', ar: 'Arabic',
    sai: 'SAI', field: 'Profile field', contains: 'Contains', onlyData: 'Show only questions with data', reset: 'Reset filters', none: '—',
    exportSettings: 'Export settings (PNG, ZIP, present mode)', size: 'Size', custom: 'Custom', width: 'Width (px)', height: 'Height (px)', ratio: 'Pixel ratio',
    bg: 'Background', white: 'White', transparent: 'Transparent', include: 'Include', incTitle: 'Title', incQuestion: 'Question text', incN: '“n =”', incFooter: 'Footer',
    footer: 'Footer text', footerHint: '{survey}, {n} and {date} are filled in for each chart. Active filters are always stated under the title. The preview on this page shows these settings.',
    dateNote: 'Dates are submission dates (Cairo time).',
    dateNoteOld: (k, t) => `Dates are submission dates (Cairo time). ${k} of ${t} completed responses were submitted before submission times were recorded: their last-save date is used instead (it can be later if the response was edited after submitting).`,
    hideId: 'Hide identity filters in exports',
    hideIdHint: 'PNG, copy, ZIP and present mode then say “Filtered to a subset of respondents” instead of the SAI or respondent text you filtered on. Date and language filters stay visible. The charts on this page still show the real filter.',
    presets: { '1920x1080': '1920 × 1080 (slide 16:9)', '1280x720': '1280 × 720', '1080x1080': '1080 × 1080 (square)', custom: 'Custom…' },
    tabQ: 'By question', tabC: k => `Comparison (${k})`, select: 'Select', exclude: 'Exclude N/A / Not sure', png: 'PNG', copy: 'Copy', order: 'Order',
    orderSurvey: 'Survey order', orderFirst: 'By % of the first option', chartType: 'Chart type',
    types: { hbar: 'Horizontal bar', bar: 'Bar', pie: 'Pie', donut: 'Donut', table: 'Data table', mean: 'Mean rank', rankdist: 'Rank distribution', stacked: '100% stacked bar', heatmap: 'Heatmap' },
    otherTexts: k => `Texts given for “Other” (${k})`, followTexts: k => `Texts in the follow-up box (${k})`,
    textQ: 'Written answers: listed here only, never exported as an image.', search: 'Search the answers', keywords: 'Most frequent words',
    noTexts: 'No written answers for the current filters.', showing: (k, t) => `${k} of ${t} answers`, hidden: 'hidden from respondents',
    noCharts: 'No questions with data for the current filters.', noGroups: 'No questions in this survey share the same answer options.',
    copied: 'Chart copied: paste it into your slide.', copyFail: 'The browser did not allow copying. Use PNG instead.', saved: 'PNG downloaded',
    zipped: k => `${k} charts downloaded as a ZIP file`, zipNone: 'Tick “Select” on the charts to export first.', presentNone: 'No charts to present.',
    notFound: 'Survey not found.', groupHead: k => `${k} questions with the same answer options`, working: 'Preparing…', badSize: 'Width and height must be between 200 and 8000 px.'
  },
  ar: {
    title: 'عرض النتائج', back: '→ إدارة الاستبيان', signOut: 'تسجيل الخروج', signIn: 'تسجيل الدخول', tokenPh: 'رمز المسؤول',
    loginHint: 'استخدم رمز المسؤول نفسه المستخدم في صفحة إدارة الاستبيان.', loginErr: 'لم يُقبل هذا الرمز.', netErr: 'تعذّر الوصول إلى الخادم. حاول مرة أخرى بعد قليل.',
    pick: 'اختر استبيانًا', completed: 'مكتملة', nAll: k => `ن = ${k} إجابة مكتملة`, nFiltered: (k, t) => `ن = ${k} من ${t} إجابة مكتملة (بعد التصفية)`,
    updated: 'آخر تحديث', refresh: 'تحديث', auto: 'تحديث تلقائي كل ٦٠ ثانية', chartLang: 'لغة الرسم', uiToggle: 'English',
    pptx: 'تصدير PowerPoint (‎.pptx)', pptMode: 'PowerPoint', pptCharts: 'رسوم قابلة للتعديل', pptPictures: 'صور',
    pptxDone: k => `نُزّل عرض PowerPoint (عدد الشرائح: ${k})`,
    present: 'عرض تقديمي', zip: 'تصدير المحدد كصور PNG (ZIP)', selAll: 'تحديد الكل', selNone: 'إلغاء التحديد', selected: k => `${k} محدد`,
    filters: 'عوامل التصفية', from: 'أُرسل من', to: 'أُرسل حتى', lang: 'لغة الإجابة', all: 'الكل', en: 'الإنجليزية', ar: 'العربية',
    sai: 'الجهاز', field: 'حقل بيانات المجيب', contains: 'يحتوي على', onlyData: 'إظهار الأسئلة التي لها بيانات فقط', reset: 'إعادة ضبط التصفية', none: '—',
    exportSettings: 'إعدادات التصدير (PNG وZIP والعرض التقديمي)', size: 'المقاس', custom: 'مخصص', width: 'العرض (بكسل)', height: 'الارتفاع (بكسل)', ratio: 'كثافة البكسل',
    bg: 'الخلفية', white: 'بيضاء', transparent: 'شفافة', include: 'تضمين', incTitle: 'العنوان', incQuestion: 'نص السؤال', incN: '«ن =»', incFooter: 'التذييل',
    footer: 'نص التذييل', footerHint: 'تُستبدل {survey} و{n} و{date} لكل رسم. تُذكر عوامل التصفية النشطة دائمًا تحت العنوان. تعرض المعاينة في هذه الصفحة هذه الإعدادات.',
    dateNote: 'التواريخ هي تواريخ الإرسال (بتوقيت القاهرة).',
    dateNoteOld: (k, t) => `التواريخ هي تواريخ الإرسال (بتوقيت القاهرة). أُرسلت ${k} من ${t} إجابة مكتملة قبل بدء تسجيل أوقات الإرسال، فيُستخدم تاريخ آخر حفظ لها بدلًا من ذلك (وقد يكون لاحقًا إذا عُدّلت الإجابة بعد إرسالها).`,
    hideId: 'إخفاء عوامل التصفية التي تكشف هوية المجيبين في التصدير',
    hideIdHint: 'تذكر عندئذ صور PNG والنسخ وملف ZIP والعرض التقديمي عبارة «مقصورة على مجموعة فرعية من المجيبين» بدل اسم الجهاز أو نص بيانات المجيب المستخدم في التصفية. تبقى تصفية التاريخ واللغة ظاهرة. تعرض الرسوم في هذه الصفحة التصفية الفعلية.',
    presets: { '1920x1080': '1920 × 1080 (شريحة 16:9)', '1280x720': '1280 × 720', '1080x1080': '1080 × 1080 (مربع)', custom: 'مخصص…' },
    tabQ: 'حسب السؤال', tabC: k => `مقارنة (${k})`, select: 'تحديد', exclude: 'استبعاد «غير منطبق / غير متأكد»', png: 'PNG', copy: 'نسخ', order: 'الترتيب',
    orderSurvey: 'ترتيب الاستبيان', orderFirst: 'حسب نسبة الخيار الأول', chartType: 'نوع الرسم',
    types: { hbar: 'أعمدة أفقية', bar: 'أعمدة', pie: 'دائري', donut: 'حلقي', table: 'جدول بيانات', mean: 'متوسط الترتيب', rankdist: 'توزيع الترتيب', stacked: 'أعمدة مكدسة ١٠٠٪', heatmap: 'خريطة حرارية' },
    otherTexts: k => `النصوص المكتوبة في «أخرى» (${k})`, followTexts: k => `النصوص في مربع المتابعة (${k})`,
    textQ: 'إجابات نصية: تُعرض هنا فقط ولا تُصدَّر أبدًا كصورة.', search: 'ابحث في الإجابات', keywords: 'الكلمات الأكثر تكرارًا',
    noTexts: 'لا توجد إجابات نصية وفق عوامل التصفية الحالية.', showing: (k, t) => `${k} من ${t} إجابة`, hidden: 'مخفي عن المجيبين',
    noCharts: 'لا توجد أسئلة لها بيانات وفق عوامل التصفية الحالية.', noGroups: 'لا توجد في هذا الاستبيان أسئلة تشترك في خيارات الإجابة نفسها.',
    copied: 'نُسخ الرسم: الصقه في الشريحة.', copyFail: 'لم يسمح المتصفح بالنسخ. استخدم PNG بدلًا من ذلك.', saved: 'نُزّلت صورة PNG',
    zipped: k => `نُزّل ${k} رسمًا في ملف ZIP`, zipNone: 'حدّد الرسوم المطلوب تصديرها أولًا («تحديد»).', presentNone: 'لا توجد رسوم للعرض.',
    notFound: 'الاستبيان غير موجود.', groupHead: k => `${k} أسئلة تشترك في خيارات الإجابة نفسها`, working: 'جارٍ التحضير…', badSize: 'يجب أن يكون العرض والارتفاع بين 200 و8000 بكسل.'
  }
};
let W = U[prefs.ui] || U.en;

const $ = (s, el = document) => el.querySelector(s);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const app = $('#app');
let toastT;
function toast(msg, ms = 2600) { const t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('show'), ms); }
function setDir() { document.documentElement.lang = prefs.ui; document.documentElement.dir = prefs.ui === 'ar' ? 'rtl' : 'ltr'; document.title = `${W.title} · Survey Admin`; }

// ── state ──
const params = new URLSearchParams(location.search);
let SLUG = params.get('survey') || '';
let DATA = null, MODEL = [], GROUPS = [], RS = [], TOTAL = 0, lastUpdate = null, tab = 'q';
const st = {};                     // per chart: { type, exn, order }
const selected = new Set();
const F = { from: '', to: '', lang: '', sai: '', field: '', text: '', only: false };
let autoTimer = null;
const measureCtx = document.createElement('canvas').getContext('2d');

function items() {
  return tab === 'c' ? GROUPS.map(g => ({ key: g.id, g })) : MODEL.map(m => ({ key: m.id, m }));
}
const allChartItems = () => MODEL.filter(m => CHART_TYPES[m.kind] && CHART_TYPES[m.kind].length).map(m => ({ key: m.id, m })).concat(GROUPS.map(g => ({ key: g.id, g })));
const inGroup = id => GROUPS.some(g => g.members.some(m => m.id === id));
function stateOf(it) {
  if (!st[it.key]) st[it.key] = { type: it.g ? 'stacked' : defaultChart(it.m), exn: false, order: 'survey' };
  return st[it.key];
}
function aggOf(it) {
  const s = stateOf(it);
  return it.g ? aggregateGroup(it.g, RS, { excludeNeutral: s.exn, order: s.order }) : aggregate(it.m, RS, { excludeNeutral: s.exn });
}
const hasData = (it, agg) => (agg || aggOf(it)).answered > 0;
function specFor(it, agg, forExport) {
  const s = stateOf(it), e = prefs.exp, lang = prefs.chart;
  return chartSpec(it, agg || aggOf(it), {
    type: s.type, lang, inc: e.inc, footer: e.footer, surveyTitle: lab(DATA.definition.title, lang) || SLUG,
    // exports (PNG, copy, ZIP) and present mode hide identifying filters unless the option is switched off; the page shows them
    date: new Date().toISOString().slice(0, 10), filters: describeFilters(F, lang, MODEL, { hideIdentity: !!forExport && e.hideId !== false }), total: RS.length,
    ordinal: it.m ? (it.m.q.type === 'yes_no' || inGroup(it.m.id)) : true,
    background: forExport === 'present' ? '#ffffff' : e.bg === 'white' ? '#ffffff' : null, order: s.order
  });
}

// ── boot ──
async function start() {
  setDir();
  await pickHost();
  if (!TOKEN) return renderLogin();
  if (!SLUG) return renderPicker();
  await load(true);
}
function renderLogin(msg) {
  app.innerHTML = `<div class="center"><form class="box" id="lf"><div class="mark" style="margin-bottom:14px">S</div><h2>${esc(W.title)}</h2><p>${esc(W.loginHint)}</p>
    <input type="password" id="tok" autocomplete="current-password" placeholder="${esc(W.tokenPh)}" aria-label="${esc(W.tokenPh)}">
    <button class="btn primary" id="loginBtn" type="submit" style="width:100%">${esc(W.signIn)}</button><div class="err" id="lerr">${esc(msg || '')}</div>
    <p style="margin:14px 0 0"><a href="#" id="uiT">${esc(W.uiToggle)}</a></p></form></div>`;
  $('#uiT').onclick = e => { e.preventDefault(); toggleUi(); renderLogin(msg); };
  $('#lf').onsubmit = async e => {
    e.preventDefault();
    TOKEN = $('#tok').value.trim(); if (!TOKEN) return;
    $('#loginBtn').disabled = true;
    try { await api('/api/admin/bootstrap'); try { sessionStorage.setItem(TOKEN_KEY, TOKEN); } catch {} start(); }
    catch (err) { TOKEN = ''; $('#loginBtn').disabled = false; $('#lerr').textContent = err.status === 401 ? W.loginErr : W.netErr; }
  };
  $('#tok').focus();
}
function signOut() { try { sessionStorage.removeItem(TOKEN_KEY); } catch {} TOKEN = ''; stopAuto(); renderLogin(); }
function authFail(err) { if (err && err.status === 401) { signOut(); $('#lerr').textContent = W.loginErr; return true; } return false; }
async function renderPicker() {
  let list = [];
  try { list = (await api('/api/admin/bootstrap')).surveys || []; } catch (err) { if (authFail(err)) return; app.innerHTML = `<div class="center"><div class="banner">${esc(W.netErr)}</div></div>`; return; }
  app.innerHTML = `<div class="plist"><h2 style="font-size:18px">${esc(W.pick)}</h2>${list.map(s => `<a href="?survey=${encodeURIComponent(s.slug)}"><span>${esc(s.title)}${s.archived ? ' <span class="pill">archived</span>' : ''}</span><span class="muted">${s.completed} ${esc(W.completed)}</span></a>`).join('')}
    <p><a href="/admin/">${esc(W.back)}</a></p></div>`;
}

async function load(first) {
  let d;
  try { d = await api('/api/admin/survey/' + encodeURIComponent(SLUG)); }
  catch (err) {
    if (authFail(err)) return;
    if (first) { app.innerHTML = `<div class="center"><div class="box"><p>${esc(err.status === 404 ? W.notFound : W.netErr)}</p><a href="/admin/insights.html">${esc(W.pick)}</a></div></div>`; return; }
    toast(W.netErr, 3500); return;
  }
  DATA = d; MODEL = questionModel(d.definition); GROUPS = comparisonGroups(MODEL); lastUpdate = new Date();
  if (first) { await fontsReady(); renderShell(); }
  else { applyFilters(); renderStat(); if (first === false) refreshCards(); }
  if (prefs.auto) startAuto();
}

// ── shell ──
function renderShell() {
  setDir();
  const def = DATA.definition, title = lab(def.title, prefs.ui) || SLUG, pf = profileFields(MODEL), e = prefs.exp;
  const opt = (v, t, cur) => `<option value="${esc(v)}"${String(v) === String(cur) ? ' selected' : ''}>${esc(t)}</option>`;
  app.innerHTML = `
  <header><div class="hd"><div class="mark">S</div><h1>${esc(W.title)}</h1><span class="muted small" style="max-width:420px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(title)}</span>
    <span class="sp"></span><a class="btn sm" href="/admin/">${esc(W.back)}</a><button class="btn sm" id="uiLang" type="button" lang="${prefs.ui === 'ar' ? 'en' : 'ar'}">${esc(W.uiToggle)}</button>
    <button class="btn sm" id="signOut" type="button">${esc(W.signOut)}</button></div></header>
  <div class="wrap">
    <div class="panel bar">
      <div class="stat"><b id="nTxt"></b> <span class="muted small" id="updTxt"></span></div><span class="sp"></span>
      <button class="btn sm" id="refreshBtn" type="button">${esc(W.refresh)}</button>
      <label class="chk"><input type="checkbox" id="autoChk"${prefs.auto ? ' checked' : ''}> ${esc(W.auto)}</label>
    </div>
    <div class="panel bar">
      <label class="chk">${esc(W.chartLang)} <select id="chartLang">${opt('en', 'English', prefs.chart)}${opt('ar', 'العربية', prefs.chart)}</select></label>
      <span class="sp"></span><span class="muted small" id="selTxt"></span>
      <button class="btn sm" id="selAll" type="button">${esc(W.selAll)}</button><button class="btn sm" id="selNone" type="button">${esc(W.selNone)}</button>
      <button class="btn sm" id="zipBtn" type="button">${esc(W.zip)}</button><button class="btn sm" id="pptxBtn" type="button">${esc(W.pptx)}</button><button class="btn primary sm" id="presentBtn" type="button">${esc(W.present)}</button>
    </div>
    <details class="panel" id="fPanel"${activeFilters(F) || F.only ? ' open' : ''}><summary>${esc(W.filters)}</summary><div class="grid">
      <div class="fld"><label for="fFrom">${esc(W.from)}</label><input type="date" id="fFrom" value="${esc(F.from)}"></div>
      <div class="fld"><label for="fTo">${esc(W.to)}</label><input type="date" id="fTo" value="${esc(F.to)}"></div>
      <div class="fld"><label for="fLang">${esc(W.lang)}</label><select id="fLang">${opt('', W.all, F.lang)}${opt('en', W.en, F.lang)}${opt('ar', W.ar, F.lang)}</select></div>
      <div class="fld"><label for="fSai">${esc(W.sai)}</label><select id="fSai">${opt('', W.all, F.sai)}${saiList(DATA.responses).map(s => opt(s, s, F.sai)).join('')}</select></div>
      ${pf.length ? `<div class="fld"><label for="fField">${esc(W.field)}</label><select id="fField">${opt('', W.none, F.field)}${pf.map(m => opt(m.id, `${m.num} ${m.short[prefs.ui] || m.short.en}`, F.field)).join('')}</select></div>
      <div class="fld"><label for="fText">${esc(W.contains)}</label><input id="fText" value="${esc(F.text)}" autocomplete="off"></div>` : ''}
      <div class="fld"><label class="chk"><input type="checkbox" id="fOnly"${F.only ? ' checked' : ''}> ${esc(W.onlyData)}</label></div>
      <div class="fld"><button class="btn sm" id="fReset" type="button">${esc(W.reset)}</button></div></div>
      <p class="hint" id="dateNote">${esc(dateNote())}</p></details>
    <details class="panel" id="ePanel"><summary>${esc(W.exportSettings)}</summary><div class="grid">
      <div class="fld"><label for="ePreset">${esc(W.size)}</label><select id="ePreset">${Object.entries(W.presets).map(([k, v]) => opt(k, v, e.preset)).join('')}</select></div>
      <div class="fld eCustom"><label for="eW">${esc(W.width)}</label><input type="number" id="eW" min="200" max="8000" value="${e.cw}"></div>
      <div class="fld eCustom"><label for="eH">${esc(W.height)}</label><input type="number" id="eH" min="200" max="8000" value="${e.ch}"></div>
      <div class="fld"><label for="eRatio">${esc(W.ratio)}</label><select id="eRatio">${[1, 2, 3].map(r => opt(r, r + '×', e.ratio)).join('')}</select></div>
      <div class="fld"><label for="eBg">${esc(W.bg)}</label><select id="eBg">${opt('white', W.white, e.bg)}${opt('transparent', W.transparent, e.bg)}</select></div>
      <div class="fld" style="grid-column:1/-1"><label>${esc(W.include)}</label><div class="bar">
        ${['title', 'question', 'n', 'footer'].map(k => `<label class="chk"><input type="checkbox" id="eInc_${k}"${e.inc[k] ? ' checked' : ''}> ${esc(W['inc' + k[0].toUpperCase() + k.slice(1)] || W.incN)}</label>`).join('')}</div></div>
      <div class="fld"><label for="ePptMode">${esc(W.pptMode)}</label><select id="ePptMode">${opt('chart', W.pptCharts, e.pptMode || 'chart')}${opt('picture', W.pptPictures, e.pptMode || 'chart')}</select></div>
      <div class="fld" style="grid-column:1/-1"><label class="chk"><input type="checkbox" id="eHideId"${e.hideId !== false ? ' checked' : ''}> ${esc(W.hideId)}</label><div class="hint">${esc(W.hideIdHint)}</div></div>
      <div class="fld" style="grid-column:1/-1"><label for="eFooter">${esc(W.footer)}</label><input id="eFooter" value="${esc(e.footer)}" placeholder="{survey} · n = {n} · {date}" style="width:100%"><div class="hint">${esc(W.footerHint)}</div></div>
    </div></details>
    <div class="tabs" role="tablist"><button id="tabQ" type="button" class="${tab === 'q' ? 'on' : ''}">${esc(W.tabQ)}</button><button id="tabC" type="button" class="${tab === 'c' ? 'on' : ''}">${esc(W.tabC(GROUPS.length))}</button></div>
    <div id="list"></div>
  </div>`;
  wireShell();
  applyFilters(); renderStat(); renderList();
}

function wireShell() {
  $('#signOut').onclick = signOut;
  $('#uiLang').onclick = () => { toggleUi(); renderShell(); };
  $('#refreshBtn').onclick = async () => { $('#refreshBtn').disabled = true; await load(false); $('#refreshBtn').disabled = false; };
  $('#autoChk').onchange = e => { prefs.auto = e.target.checked; savePrefs(); prefs.auto ? startAuto() : stopAuto(); };
  $('#chartLang').onchange = e => { prefs.chart = e.target.value; savePrefs(); refreshCards(); };
  $('#selAll').onclick = () => { document.querySelectorAll('#list .card:not(.off) input.sel').forEach(c => { c.checked = true; selected.add(c.dataset.key); }); renderSel(); };
  $('#selNone').onclick = () => { selected.clear(); document.querySelectorAll('#list input.sel').forEach(c => { c.checked = false; }); renderSel(); };
  $('#zipBtn').onclick = exportZip;
  $('#pptxBtn').onclick = exportPptx;
  $('#presentBtn').onclick = present;
  const fset = (id, k, ev = 'change') => { const el = $('#' + id); if (el) el.addEventListener(ev, () => { F[k] = el.type === 'checkbox' ? el.checked : el.value; applyFilters(); renderStat(); refreshCards(); }); };
  fset('fFrom', 'from'); fset('fTo', 'to'); fset('fLang', 'lang'); fset('fSai', 'sai'); fset('fField', 'field'); fset('fText', 'text', 'input'); fset('fOnly', 'only');
  $('#fReset').onclick = () => { Object.assign(F, { from: '', to: '', lang: '', sai: '', field: '', text: '', only: false }); renderShell(); };
  const e = prefs.exp, showCustom = () => document.querySelectorAll('.eCustom').forEach(x => { x.style.display = e.preset === 'custom' ? '' : 'none'; });
  showCustom();
  const eset = (id, fn) => $('#' + id).addEventListener('change', ev => { fn(ev.target); savePrefs(); showCustom(); refreshCards(); });
  eset('ePreset', t => { e.preset = t.value; }); eset('eW', t => { e.cw = Number(t.value) || 1600; }); eset('eH', t => { e.ch = Number(t.value) || 900; });
  eset('eRatio', t => { e.ratio = Number(t.value) || 2; }); eset('eBg', t => { e.bg = t.value; });
  ['title', 'question', 'n', 'footer'].forEach(k => eset('eInc_' + k, t => { e.inc[k] = t.checked; }));
  eset('eHideId', t => { e.hideId = t.checked; });
  eset('ePptMode', t => { e.pptMode = t.value; });
  $('#eFooter').addEventListener('input', ev => { e.footer = ev.target.value; savePrefs(); clearTimeout(wireShell.ft); wireShell.ft = setTimeout(refreshCards, 250); });
  $('#tabQ').onclick = () => { tab = 'q'; renderShell(); };
  $('#tabC').onclick = () => { tab = 'c'; renderShell(); };
}
// the date filter uses the submission date; responses submitted before submission times were recorded use their last save
function dateNote() {
  const done = DATA.responses.filter(r => r.is_complete), old = done.filter(usesLastSave).length;
  return old ? W.dateNoteOld(old, done.length) : W.dateNote;
}
function toggleUi() { prefs.ui = prefs.ui === 'ar' ? 'en' : 'ar'; W = U[prefs.ui]; savePrefs(); setDir(); }
function applyFilters() { TOTAL = DATA.responses.filter(r => r.is_complete).length; RS = filterResponses(DATA.responses, F); }
function renderStat() {
  const nt = $('#nTxt'); if (!nt) return;
  nt.textContent = activeFilters(F) ? W.nFiltered(RS.length, TOTAL) : W.nAll(TOTAL);
  const dn = $('#dateNote'); if (dn) dn.textContent = dateNote();
  $('#updTxt').textContent = `· ${W.updated} ${lastUpdate.toLocaleTimeString(prefs.ui === 'ar' ? 'ar-EG-u-nu-latn' : 'en-GB')}`;
}
function renderSel() { $('#selTxt').textContent = selected.size ? W.selected(selected.size) : ''; }
function startAuto() { stopAuto(); autoTimer = setInterval(() => { if (document.visibilityState === 'visible' && DATA) load(false); }, 60000); }
function stopAuto() { if (autoTimer) clearInterval(autoTimer); autoTimer = null; }

// ── cards ──
let observer = null;
function renderList() {
  const list = $('#list');
  if (observer) observer.disconnect();
  observer = new IntersectionObserver(entries => entries.forEach(en => {
    const c = en.target.querySelector('canvas'); if (!c) return;
    c._visible = en.isIntersecting;
    if (en.isIntersecting) { if (c._dirty !== false) draw(en.target); }
    else if (c.width > 1) { c._dirty = true; c.width = 1; c.height = 1; }     // free the pixels of charts far off-screen
  }), { rootMargin: '900px 0px' });
  const its = items();
  if (tab === 'c' && !its.length) { list.innerHTML = `<div class="panel empty">${esc(W.noGroups)}</div>`; return; }
  let html = '', sec = -1;
  its.forEach(it => {
    if (it.m && it.m.si !== sec) { sec = it.m.si; html += `<h2 class="sec-h">${esc(it.m.section[prefs.ui] || it.m.section.en)}</h2>`; }
    html += cardHtml(it);
  });
  list.innerHTML = html + `<div class="panel empty" id="noData" style="display:none">${esc(W.noCharts)}</div>`;
  its.forEach(it => wireCard(it));
  refreshCards();
  renderSel();
}
function cardHtml(it) {
  const s = stateOf(it), types = it.g ? CHART_TYPES.group : CHART_TYPES[it.m.kind] || [];
  const chartable = types.length > 0;
  const head = it.g
    ? `<span class="qn">${esc(it.g.members.map(m => m.num).join(', ').replace(/^(.{60}).+$/, '$1…'))}</span><span class="t">${esc(W.groupHead(it.g.members.length))}</span>`
    : `<span class="qn">${esc(it.m.num)}</span><span class="t" title="${esc(it.m.label[prefs.ui] || it.m.label.en)}">${esc(it.m.short[prefs.ui] || it.m.short.en)}</span>${it.m.q.hidden ? `<span class="pill">${esc(W.hidden)}</span>` : ''}`;
  const hasNeutral = it.g ? it.g.hasNeutral : it.m.hasNeutral;
  const ctrls = chartable ? `
    <select class="ctype" aria-label="${esc(W.chartType)}">${types.map(t => `<option value="${t}"${t === s.type ? ' selected' : ''}>${esc(W.types[t])}</option>`).join('')}</select>
    ${it.g ? `<select class="corder" aria-label="${esc(W.order)}"><option value="survey"${s.order === 'survey' ? ' selected' : ''}>${esc(W.orderSurvey)}</option><option value="first"${s.order === 'first' ? ' selected' : ''}>${esc(W.orderFirst)}</option></select>` : ''}
    ${hasNeutral ? `<label class="chk"><input type="checkbox" class="exn"${s.exn ? ' checked' : ''}> ${esc(W.exclude)}</label>` : ''}
    <label class="chk"><input type="checkbox" class="sel" data-key="${esc(it.key)}"${selected.has(it.key) ? ' checked' : ''}> ${esc(W.select)}</label>
    <button class="btn sm png" type="button">${esc(W.png)}</button><button class="btn sm copy" type="button">${esc(W.copy)}</button>` : '';
  const body = chartable
    ? `<div class="cv${prefs.exp.bg === 'transparent' ? ' checker' : ''}"><canvas role="img"></canvas></div><div class="extra"></div>`
    : `<div class="txt-body"><div><p class="note-t">${esc(W.textQ)}</p><input type="search" class="tsearch" placeholder="${esc(W.search)}" aria-label="${esc(W.search)}" style="width:100%"><p class="muted small tcount" style="margin-top:6px"></p><ul class="tl tlist"></ul></div>
       <div><div class="small" style="font-weight:600;color:var(--soft)">${esc(W.keywords)}</div><div class="kw"></div></div></div>`;
  return `<section class="card" data-key="${esc(it.key)}" data-kind="${it.g ? 'group' : it.m.kind}"${it.m ? ` data-qtype="${esc(it.m.q.type)}"` : ''}><div class="card-hd">${head}<span class="sp"></span>${ctrls}</div>${body}</section>`;
}
const cardOf = key => document.querySelector(`#list .card[data-key="${CSS.escape(key)}"]`);
const itemOf = key => (GROUPS.find(g => g.id === key) ? { key, g: GROUPS.find(g => g.id === key) } : { key, m: MODEL.find(m => m.id === key) });
function wireCard(it) {
  const card = cardOf(it.key), s = stateOf(it);
  const on = (sel, ev, fn) => { const el = card.querySelector(sel); if (el) el.addEventListener(ev, fn); };
  on('.ctype', 'change', e => { s.type = e.target.value; draw(card); });
  on('.corder', 'change', e => { s.order = e.target.value; draw(card); });
  const cur = () => itemOf(it.key);          // the model is rebuilt on every refresh
  on('.exn', 'change', e => { s.exn = e.target.checked; draw(card); fillExtra(card, cur()); });
  on('.sel', 'change', e => { e.target.checked ? selected.add(it.key) : selected.delete(it.key); renderSel(); });
  on('.png', 'click', () => downloadPng(cur()));
  on('.copy', 'click', () => copyPng(cur()));
  on('.tsearch', 'input', () => fillText(card, cur()));
  const cv = card.querySelector('canvas');
  if (cv) {
    cv.addEventListener('mousemove', ev => {
      const tip = $('#tip'), h = cv._hits && hitAt(cv._hits, ev.offsetX / cv._k, ev.offsetY / cv._k);
      if (!h) { tip.style.display = 'none'; return; }
      tip.textContent = h.tip; tip.dir = prefs.chart === 'ar' ? 'rtl' : 'ltr'; tip.style.display = 'block';
      const x = Math.min(ev.clientX + 14, innerWidth - tip.offsetWidth - 8); tip.style.left = x + 'px'; tip.style.top = (ev.clientY + 16) + 'px';
    });
    cv.addEventListener('mouseleave', () => { $('#tip').style.display = 'none'; });
    observer.observe(card);
  }
}
// after filters / data / chart language / export settings change: visibility, texts and charts
function refreshCards() {
  let shown = 0;
  items().forEach(it => {
    const card = cardOf(it.key); if (!card) return;
    const agg = aggOf(it), off = F.only && !hasData(it, agg);
    card.classList.toggle('off', off); if (!off) shown++;
    const cvw = card.querySelector('.cv');
    if (cvw) { cvw.classList.toggle('checker', prefs.exp.bg === 'transparent'); const c = cvw.querySelector('canvas'); c._dirty = true; if (c._visible && !off) draw(card); fillExtra(card, it, agg); }
    else fillText(card, it, agg);
  });
  const nd = $('#noData'); if (nd) nd.style.display = shown ? 'none' : '';
}
function draw(card) {
  const it = itemOf(card.dataset.key), c = card.querySelector('canvas'); if (!c || card.classList.contains('off')) return;
  const spec = specFor(it), cw = c.parentElement.clientWidth || 900, k = cw / LOGICAL_W, dpr = Math.min(2, window.devicePixelRatio || 1);
  const H = naturalHeight(measureCtx, spec);
  c.style.height = Math.round(H * k) + 'px';
  c.width = Math.round(cw * dpr); c.height = Math.round(H * k * dpr);
  const ctx = c.getContext('2d'); ctx.setTransform(k * dpr, 0, 0, k * dpr, 0, 0);
  c._hits = renderChart(ctx, spec, LOGICAL_W, H).hits; c._k = k; c._dirty = false;
  c.setAttribute('aria-label', [spec.title, spec.subtitle].filter(Boolean).join('. '));
  c.dataset.drawn = spec.type; c.dataset.lang = spec.lang;
}
// "Other" / follow-up texts under a chart (page only)
function fillExtra(card, it, agg) {
  const box = card.querySelector('.extra'); if (!box || it.g) return;
  agg = agg || aggOf(it);
  const parts = [];
  if (agg.others && agg.others.length) parts.push([W.otherTexts(agg.others.length), agg.others]);
  if (agg.followups && agg.followups.length) parts.push([W.followTexts(agg.followups.length), agg.followups]);
  const open = new Set([...box.querySelectorAll('details[open]')].map(d => d.dataset.i));
  box.innerHTML = parts.map(([h, list], i) => `<details data-i="${i}"${open.has(String(i)) ? ' open' : ''}><summary>${esc(h)}</summary><ul class="tl">${list.map(t => `<li dir="auto">${esc(t)}</li>`).join('')}</ul></details>`).join('');
}
function fillText(card, it, agg) {
  agg = agg || aggOf(it);
  const q = (card.querySelector('.tsearch').value || '').trim().toLowerCase();
  const list = agg.items || [], hits = q ? list.filter(x => x.text.toLowerCase().includes(q)) : list;
  const mark = t => { const s = esc(t); if (!q) return s; const re = new RegExp(esc(q).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'); return s.replace(re, m => `<mark>${m}</mark>`); };
  card.querySelector('.tcount').textContent = list.length ? W.showing(hits.length, list.length) : '';
  card.querySelector('.tlist').innerHTML = list.length ? hits.slice(0, 300).map(x => `<li dir="auto">${mark(x.text)}</li>`).join('') : `<li class="muted" style="background:none;border:0">${esc(W.noTexts)}</li>`;
  const kw = agg.keywords || [], max = Math.max(1, ...kw.map(k => k[1]));
  card.querySelector('.kw').innerHTML = kw.slice(0, 20).map(([w, n]) => `<div><span><bdi>${esc(w)}</bdi></span><i style="width:${Math.round(n / max * 100)}%"></i><b>${n}</b></div>`).join('');
}

// ── export ──
function exportSize() {
  const e = prefs.exp;
  if (e.preset === 'custom') {
    const w = Math.round(e.cw), h = Math.round(e.ch);
    if (!(w >= 200 && w <= 8000 && h >= 200 && h <= 8000)) throw new Error(W.badSize);
    return [w, h];
  }
  return e.preset.split('x').map(Number);
}
async function renderBlob(it, mode = 'export') {
  await fontsReady();                       // never rasterise with a fallback font
  const [w, h] = exportSize(), r = prefs.exp.ratio || 1, c = document.createElement('canvas');
  c.width = w * r; c.height = h * r;
  const s = c.width / LOGICAL_W, ctx = c.getContext('2d');
  ctx.setTransform(s, 0, 0, s, 0, 0);
  renderChart(ctx, specFor(it, null, mode), LOGICAL_W, c.height / s);
  return new Promise((res, rej) => c.toBlob(b => (b ? res(b) : rej(new Error('toBlob'))), 'image/png'));
}
const safe = s => String(s).toLowerCase().replace(/[^a-z0-9_-]+/g, '-').replace(/^-+|-+$/g, '') || 'x';
function fileName(it) {
  const id = it.g ? 'compare-' + it.g.id : (/^q/i.test(it.m.id) ? it.m.id : 'q' + it.m.id);
  return `${safe(SLUG)}_${safe(id)}_${stateOf(it).type}_${prefs.chart}.png`;
}
function saveBlob(blob, name) {
  const a = document.createElement('a'), url = URL.createObjectURL(blob);
  a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}
async function downloadPng(it) {
  try { saveBlob(await renderBlob(it), fileName(it)); toast(W.saved); } catch (e) { toast(e.message || String(e), 3500); }
}
async function copyPng(it) {
  try {
    if (!navigator.clipboard || typeof ClipboardItem === 'undefined') throw new Error('no clipboard');
    exportSize();
    await navigator.clipboard.write([new ClipboardItem({ 'image/png': renderBlob(it) })]);
    toast(W.copied);
  } catch (e) { toast(e && e.message === W.badSize ? W.badSize : W.copyFail, 3500); }
}
// PowerPoint deck: same selection rule as present mode (selected charts, else every chart with data on the current tab),
// same filters, chart language and identity option as the other exports; text questions are never included
async function exportPptx() {
  const pool = (selected.size ? allChartItems().filter(it => selected.has(it.key)) : items().filter(it => it.g || (CHART_TYPES[it.m.kind] || []).length).filter(it => hasData(it)))
    .filter(it => it.g || (CHART_TYPES[it.m.kind] || []).length);
  if (!pool.length) { toast(W.presentNone); return; }
  const btn = $('#pptxBtn'); btn.disabled = true; const label = btn.textContent; btn.textContent = W.working;
  try {
    const [{ buildDeck }, { buildPptx, BOX }] = await Promise.all([import('/insights-pptx.js'), import('/pptx.js')]);
    const e = prefs.exp, lang = prefs.chart, mode = e.pptMode === 'picture' ? 'picture' : 'chart', date = new Date().toISOString().slice(0, 10);
    const all = { title: true, question: true, n: true, footer: true };
    const entries = [];
    if (mode === 'picture') await fontsReady();
    for (const it of pool) {
      const agg = aggOf(it), s = stateOf(it);
      const spec = chartSpec(it, agg, { type: s.type, lang, inc: all, footer: e.footer, surveyTitle: lab(DATA.definition.title, lang) || SLUG, date,
        filters: describeFilters(F, lang, MODEL, { hideIdentity: e.hideId !== false }), total: RS.length,
        ordinal: it.m ? (it.m.q.type === 'yes_no' || inGroup(it.m.id)) : true, background: '#ffffff', order: s.order });
      const entry = { item: it, agg, spec, type: s.type, excludeNeutral: s.exn };
      if (mode === 'picture') {        // the page's own renderer, chart only (the slide carries title, n and footer)
        const w = 1920, h = Math.round(w * BOX.content.cy / BOX.content.cx), c = document.createElement('canvas');
        c.width = w; c.height = h; const k = w / LOGICAL_W, ctx = c.getContext('2d'); ctx.setTransform(k, 0, 0, k, 0, 0);
        renderChart(ctx, { ...spec, title: undefined, question: undefined, subtitle: undefined, footer: undefined }, LOGICAL_W, h / k);
        entry.png = new Uint8Array(await (await new Promise(r => c.toBlob(r, 'image/png'))).arrayBuffer()); entry.pngW = w; entry.pngH = h;
      }
      entries.push(entry);
    }
    const deck = buildDeck(entries, { lang, mode, surveyTitle: lab(DATA.definition.title, lang) || SLUG, total: RS.length, date, created: new Date().toISOString().replace(/\.\d+Z$/, 'Z'),
      filters: describeFilters(F, lang, MODEL, { hideIdentity: e.hideId !== false }) });
    saveBlob(new Blob([buildPptx(deck)], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }), `${safe(SLUG)}_${lang}_${date}.pptx`);
    toast(W.pptxDone(deck.slides.length));
  } catch (err) { toast(err.message || String(err), 4000); }
  finally { btn.disabled = false; btn.textContent = label; }
}

async function exportZip() {
  const its = allChartItems().filter(it => selected.has(it.key));
  if (!its.length) { toast(W.zipNone, 3000); return; }
  const btn = $('#zipBtn'); btn.disabled = true; const label = btn.textContent; btn.textContent = W.working;
  try {
    const files = [];
    for (const it of its) files.push({ name: fileName(it), data: new Uint8Array(await (await renderBlob(it)).arrayBuffer()) });
    saveBlob(new Blob([zip(files)], { type: 'application/zip' }), `${safe(SLUG)}_charts_${prefs.chart}.zip`);
    toast(W.zipped(files.length));
  } catch (e) { toast(e.message || String(e), 3500); }
  finally { btn.disabled = false; btn.textContent = label; }
}

// ── present mode: one chart per slide, export styling, chart language and current filters ──
let slides = [], slideAt = 0;
function present() {
  const pool = (selected.size ? allChartItems().filter(it => selected.has(it.key)) : items().filter(it => it.g || (CHART_TYPES[it.m.kind] || []).length))
    .filter(it => hasData(it));
  if (!pool.length) { toast(W.presentNone); return; }
  slides = pool; slideAt = 0;
  const ov = $('#present'); ov.classList.add('on'); ov.dir = prefs.chart === 'ar' ? 'rtl' : 'ltr';
  $('#pClose').title = 'Esc';
  try { if (ov.requestFullscreen) ov.requestFullscreen().catch(() => {}); } catch {}
  drawSlide();
  document.addEventListener('keydown', presentKeys);
  addEventListener('resize', drawSlide);
}
function drawSlide() {
  const ov = $('#present'); if (!ov.classList.contains('on')) return;
  const c = ov.querySelector('canvas'), w = innerWidth, h = innerHeight, dpr = Math.min(2, devicePixelRatio || 1);
  c.width = Math.round(w * dpr); c.height = Math.round(h * dpr);
  const s = c.width / LOGICAL_W, ctx = c.getContext('2d'); ctx.setTransform(s, 0, 0, s, 0, 0);
  const it = slides[slideAt];
  renderChart(ctx, specFor(it, null, 'present'), LOGICAL_W, c.height / s);
  c.dataset.key = it.key;
  $('#pCount').textContent = `${slideAt + 1} / ${slides.length}`;
}
function presentKeys(e) {
  if (e.key === 'Escape') return closePresent();
  if (['ArrowRight', 'PageDown', ' ', 'ArrowDown'].includes(e.key)) { slideAt = Math.min(slides.length - 1, slideAt + 1); drawSlide(); e.preventDefault(); }
  if (['ArrowLeft', 'PageUp', 'ArrowUp'].includes(e.key)) { slideAt = Math.max(0, slideAt - 1); drawSlide(); e.preventDefault(); }
  if (e.key === 'Home') { slideAt = 0; drawSlide(); }
  if (e.key === 'End') { slideAt = slides.length - 1; drawSlide(); }
}
function closePresent() {
  $('#present').classList.remove('on');
  document.removeEventListener('keydown', presentKeys); removeEventListener('resize', drawSlide);
  try { if (document.fullscreenElement) document.exitFullscreen().catch(() => {}); } catch {}
}
$('#pPrev').onclick = () => { slideAt = Math.max(0, slideAt - 1); drawSlide(); };
$('#pNext').onclick = () => { slideAt = Math.min(slides.length - 1, slideAt + 1); drawSlide(); };
$('#pClose').onclick = closePresent;
document.addEventListener('fullscreenchange', () => { if (!document.fullscreenElement && $('#present').classList.contains('on')) drawSlide(); });

// redraw visible charts when the window width changes
let lastW = innerWidth;
addEventListener('resize', () => { if (Math.abs(innerWidth - lastW) < 8 || !DATA || !$('#list')) return; lastW = innerWidth; document.querySelectorAll('#list canvas').forEach(c => { c._dirty = true; if (c._visible) draw(c.closest('.card')); }); });

start().catch(() => { app.innerHTML = `<div class="center"><div class="banner">${esc(W.netErr)}</div></div>`; });
