// PowerPoint (.pptx) writer: PresentationML written by hand and packed with the stored ZIP of xlsx.js. No dependency,
// runs in the browser and in Node. Native charts carry an embedded workbook (so "Edit Data" works in PowerPoint);
// tables, pictures, speaker notes, a slide master with title / chart layouts (left-to-right and right-to-left).
//
// deck: { lang: 'en'|'ar', title, slides: [ slide ] }
//   slide: { kind: 'title', title, lines: [text], notes }
//        | { kind: 'content', title, sub, footer, notes, chart | table | image | message }
//   chart:   { type: 'bar'|'col'|'pie'|'doughnut'|'stacked', categories: [text], numFmt: '0%'|'0.00'|'0',
//              min, max, majorUnit, legend: 'none'|'top'|'side',
//              series: [{ name, values: [number], color, pointColors: [hex], labels: [text|null], labelColors: [hex] }] }
//   table:   { head: [text], rows: [[text]], fills: [[hex|null]], colors: [[hex|null]], firstColFrac, heat: bool }
//   image:   { png: Uint8Array, alt }
//   message: text
import { buildXlsx, zip, xmlText as X, colName, S as XS } from './xlsx.js';

const IN = 914400;
export const SLIDE = { cx: 12192000, cy: 6858000 };                    // 13.333 × 7.5 in (16:9)
const M = Math.round(0.6 * IN), CW = SLIDE.cx - 2 * M;
export const BOX = {                                                    // layout of a content slide (EMU, left-to-right)
  accent: { x: M, y: Math.round(0.42 * IN), cx: Math.round(0.45 * IN), cy: Math.round(0.055 * IN) },
  title: { x: M, y: Math.round(0.55 * IN), cx: CW, cy: Math.round(0.95 * IN) },
  sub: { x: M, y: Math.round(1.52 * IN), cx: CW, cy: Math.round(0.42 * IN) },
  content: { x: M, y: Math.round(2.05 * IN), cx: CW, cy: Math.round(4.6 * IN) },
  rule: { x: M, y: Math.round(6.86 * IN), cx: CW, cy: 9525 },
  footer: { x: M, y: Math.round(6.93 * IN), cx: CW - Math.round(1.2 * IN), cy: Math.round(0.32 * IN) },
  num: { x: M + CW - Math.round(1.0 * IN), y: Math.round(6.93 * IN), cx: Math.round(1.0 * IN), cy: Math.round(0.32 * IN) }
};
export const COL = { ink: '0A2540', soft: '28415F', muted: '5D7591', blue: '135CA8', sky: 'E8F2FC', line: 'D8E2EE', grid: 'E3EAF3', axis: 'B6C6D8', white: 'FFFFFF' };
const FONT = { latin: 'Calibri', cs: 'Arial' };       // installed with Office; Arial carries the Arabic glyphs
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS_P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const NS_C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = t => `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${t}`;
const CT = t => `application/vnd.openxmlformats-officedocument.${t}`;
const hex = c => String(c || '000000').replace('#', '').toUpperCase();
const lum = h => { const n = parseInt(hex(h), 16), f = v => { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); }; return 0.2126 * f(n >> 16 & 255) + 0.7152 * f(n >> 8 & 255) + 0.0722 * f(n & 255); };
export const textOn = fill => (lum(fill) < 0.33 ? COL.white : COL.ink);
const mirror = (b, rtl) => (rtl ? { ...b, x: SLIDE.cx - b.x - b.cx } : b);
const xfrm = b => `<a:xfrm><a:off x="${Math.round(b.x)}" y="${Math.round(b.y)}"/><a:ext cx="${Math.round(b.cx)}" cy="${Math.round(b.cy)}"/></a:xfrm>`;
const fill = c => `<a:solidFill><a:srgbClr val="${hex(c)}"/></a:solidFill>`;

// ── text ──
function rPr(o, rtl, tag = 'a:rPr') {
  return `<${tag} lang="${rtl ? 'ar-EG' : 'en-US'}" altLang="en-US" sz="${Math.round((o.size || 14) * 100)}"${o.bold ? ' b="1"' : ''} dirty="0">${fill(o.color || COL.ink)}<a:latin typeface="${FONT.latin}"/><a:cs typeface="${FONT.cs}"/></${tag}>`;
}
// Runs of a right-to-left paragraph. Office shapes digits by the language of the run: in an "ar-EG" run it shows
// Arabic-Indic digits and detaches them from Latin text ("IPSAS ٤٣", "٢٥Q"). So every stretch of Latin letters and
// digits (with the spaces and . , : % - / inside it: "IPSAS 43", "2026-11-30", "45%") is its own "en-US" run; the rest
// stays "ar-EG". Checked in PowerPoint 16: Latin digits, and "IPSAS 43", dates, "Q25", "2.33 (ن = 9)" keep their order.
const LATIN_RUN = /([A-Za-z0-9]+(?:[ .,:%\-\/]+[A-Za-z0-9]+)*%?)/;
export function runsOf(text, rtl) {
  const t = String(text == null ? '' : text);
  if (!t) return [];
  if (!rtl) return [{ t, lang: 'en-US' }];
  return t.split(LATIN_RUN).filter(Boolean).map(s => ({ t: s, lang: /^[A-Za-z0-9]/.test(s) && LATIN_RUN.test(s) ? 'en-US' : 'ar-EG' }));
}
const runRPr = (o, lang) => `<a:rPr lang="${lang}" altLang="en-US" sz="${Math.round((o.size || 14) * 100)}"${o.bold ? ' b="1"' : ''} dirty="0">${fill(o.color || COL.ink)}<a:latin typeface="${FONT.latin}"/><a:cs typeface="${FONT.cs}"/></a:rPr>`;
// one paragraph; right-to-left paragraphs are right-aligned and marked rtl. Text without any Arabic letter (a number,
// "50% (6)") is written as a left-to-right paragraph even on an Arabic slide, so it always reads the same way.
const ARABIC = /[؀-ۿݐ-ݿﭐ-﷿ﹰ-﻿]/;
export function para(text, o = {}, rtl = false) {
  const algn = o.align === 'ctr' ? 'ctr' : (o.align === 'end') !== rtl ? 'r' : 'l';
  const dir = rtl && ARABIC.test(String(text == null ? '' : text));
  return `<a:p><a:pPr algn="${algn}"${dir ? ' rtl="1"' : ''}/>${runsOf(text, dir).map(r => `<a:r>${runRPr(o, r.lang)}<a:t>${X(r.t)}</a:t></a:r>`).join('')}${rPr(o, rtl, 'a:endParaRPr')}</a:p>`;
}
// Chart strings are single runs and their digits follow the text around them (checked in PowerPoint 16): digits after
// an Arabic letter, or in a label containing one, turn Arabic-Indic; after Latin text ("Q11", "IPSAS 43") or in a purely
// numeric label they stay Latin. Callers therefore keep Arabic letters away from numbers in chart strings (insights-pptx
// writes "(n = 12)" there); slide text, tables and notes use runsOf and keep "ن".
function sp(id, name, box, body, o = {}) {
  const ph = o.ph ? `<p:ph${o.ph}/>` : '';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${X(name)}"/><p:cNvSpPr${o.ph ? '><a:spLocks noGrp="1"/></p:cNvSpPr>' : o.txBox ? ' txBox="1"/>' : '/>'}<p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
    `<p:spPr>${xfrm(box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${o.fill ? fill(o.fill) + '<a:ln><a:noFill/></a:ln>' : '<a:noFill/>'}</p:spPr>` +
    (body != null ? `<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="${o.anchor || 't'}"><a:normAutofit/></a:bodyPr><a:lstStyle/>${body}</p:txBody>` : '') + '</p:sp>';
}
const grpHead = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

// ── theme, master, layouts, notes master ──
function themeXml(name) {
  const fills = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3);
  const lines = [6350, 12700, 19050].map(w => `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`).join('');
  const font = `<a:latin typeface="${FONT.latin}"/><a:ea typeface=""/><a:cs typeface="${FONT.cs}"/>`;
  const c = (n, v) => `<a:${n}><a:srgbClr val="${v}"/></a:${n}>`;
  return HEAD + `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${name}"><a:themeElements>` +
    `<a:clrScheme name="SAI Survey">${c('dk1', '0A2540')}${c('lt1', 'FFFFFF')}${c('dk2', '28415F')}${c('lt2', 'F3F6FA')}${c('accent1', '135CA8')}${c('accent2', '3A7FC1')}${c('accent3', '6AA3D8')}${c('accent4', '9CC3E8')}${c('accent5', '0B3C74')}${c('accent6', 'B7C1CC')}${c('hlink', '135CA8')}${c('folHlink', '5D7591')}</a:clrScheme>` +
    `<a:fontScheme name="SAI Survey"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont></a:fontScheme>` +
    `<a:fmtScheme name="SAI Survey"><a:fillStyleLst>${fills}</a:fillStyleLst><a:lnStyleLst>${lines}</a:lnStyleLst>` +
    `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>${fills}</a:bgFillStyleLst></a:fmtScheme>` +
    '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';
}
const CLRMAP = 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
const lvl = (tag, sz, o = '') => `<a:${tag}${o}><a:defRPr sz="${sz}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:${tag}>`;
function masterXml(nLayouts) {
  const ph = (id, name, type, box, idx) => sp(id, name, box, para(''), { ph: ` type="${type}"${idx ? ` sz="quarter" idx="${idx}"` : ''}` });
  return HEAD + `<p:sldMaster ${NS_P}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>${grpHead}` +
    ph(2, 'Title Placeholder 1', 'title', BOX.title) + sp(3, 'Text Placeholder 2', BOX.content, para(''), { ph: ' type="body" idx="1"' }) +
    ph(4, 'Footer Placeholder 3', 'ftr', BOX.footer, 3) + ph(5, 'Slide Number Placeholder 4', 'sldNum', BOX.num, 4) +
    `</p:spTree></p:cSld><p:clrMap ${CLRMAP}/><p:sldLayoutIdLst>${Array.from({ length: nLayouts }, (_, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="rId${i + 1}"/>`).join('')}</p:sldLayoutIdLst>` +
    `<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="2400" b="1"><a:solidFill><a:srgbClr val="${COL.ink}"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr></p:titleStyle>` +
    `<p:bodyStyle>${lvl('lvl1pPr', 1600, ' marL="0" indent="0" algn="l"').replace('<a:defRPr', '<a:buNone/><a:defRPr')}</p:bodyStyle><p:otherStyle>${lvl('lvl1pPr', 1200)}</p:otherStyle></p:txStyles></p:sldMaster>`;
}
// layouts: 1 title (LTR), 2 content (LTR), 3 title (RTL), 4 content (RTL); decorative shapes are mirrored for right-to-left
const LAYOUTS = [{ name: 'Title', title: true, rtl: false }, { name: 'Chart', title: false, rtl: false }, { name: 'Title (RTL)', title: true, rtl: true }, { name: 'Chart (RTL)', title: false, rtl: true }];
export const TITLE_BOX = {
  band: { x: 0, y: 0, cx: Math.round(0.16 * IN), cy: SLIDE.cy },
  accent: { x: M, y: Math.round(2.05 * IN), cx: Math.round(0.8 * IN), cy: Math.round(0.07 * IN) },
  title: { x: M, y: Math.round(2.25 * IN), cx: CW, cy: Math.round(1.7 * IN) },
  lines: { x: M, y: Math.round(4.15 * IN), cx: CW, cy: Math.round(1.9 * IN) }
};
function layoutXml(L) {
  const r = L.rtl, deco = L.title
    ? sp(2, 'Band', mirror(TITLE_BOX.band, r), null, { fill: COL.blue }) + sp(3, 'Accent', mirror(TITLE_BOX.accent, r), null, { fill: COL.blue }) +
      sp(4, 'Title 3', TITLE_BOX.title, para('', { size: 36, bold: true }, r), { ph: ' type="ctrTitle"', anchor: 'b' }) +
      sp(5, 'Subtitle 4', TITLE_BOX.lines, para('', { size: 16, color: COL.muted }, r), { ph: ' type="subTitle" idx="1"' })
    : sp(2, 'Accent', mirror(BOX.accent, r), null, { fill: COL.blue }) + sp(3, 'Rule', BOX.rule, null, { fill: COL.line }) +
      sp(4, 'Title 3', BOX.title, para('', { size: 24, bold: true }, r), { ph: ' type="title"' });
  const tail = sp(6, 'Footer 5', mirror(BOX.footer, r), para('', { size: 9, color: COL.muted }, r), { ph: ' type="ftr" sz="quarter" idx="11"' }) +
    sp(7, 'Slide Number 6', mirror(BOX.num, r), para('', { size: 9, color: COL.muted, align: 'end' }, r), { ph: ' type="sldNum" sz="quarter" idx="12"' });
  return HEAD + `<p:sldLayout ${NS_P} type="${L.title ? 'title' : 'titleOnly'}" preserve="1"><p:cSld name="${X(L.name)}"><p:spTree>${grpHead}${deco}${tail}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
}
function notesMasterXml() {
  return HEAD + `<p:notesMaster ${NS_P}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${grpHead}` +
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${para('')}</p:txBody></p:sp>` +
    `</p:spTree></p:cSld><p:clrMap ${CLRMAP}/><p:notesStyle>${lvl('lvl1pPr', 1200, ' marL="0" algn="l"')}</p:notesStyle></p:notesMaster>`;
}
function notesSlideXml(text, rtl) {
  const paras = String(text || '').split('\n').map(l => para(l, { size: 12 }, rtl)).join('') || para('');
  return HEAD + `<p:notes ${NS_P}><p:cSld><p:spTree>${grpHead}` +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
    `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="3"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>` +
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>';
}

// ── charts ──
// chart text: right-to-left paragraphs for Arabic, but tagged en-US so numbers keep Latin digits (see runsOf)
const chartTx = (sz, color, rtl, bold) => `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr${rtl ? ' rtl="1"' : ''}><a:defRPr lang="en-US" sz="${Math.round(sz * 100)}"${bold ? ' b="1"' : ''}>${fill(color)}<a:latin typeface="${FONT.latin}"/><a:cs typeface="${FONT.cs}"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
const SHOW = '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';
function dLbls(s, pos, rtl, size) {
  const one = (t, i) => (t == null || t === ''
    ? `<c:dLbl><c:idx val="${i}"/><c:delete val="1"/></c:dLbl>`
    : `<c:dLbl><c:idx val="${i}"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr${rtl ? ' rtl="1"' : ''}/><a:r><a:rPr lang="en-US" sz="${Math.round(size * 100)}" b="1">${fill((s.labelColors && s.labelColors[i]) || COL.ink)}<a:latin typeface="${FONT.latin}"/><a:cs typeface="${FONT.cs}"/></a:rPr><a:t>${X(t)}</a:t></a:r></a:p></c:rich></c:tx>` +
      `<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${pos ? `<c:dLblPos val="${pos}"/>` : ''}${SHOW}</c:dLbl>`);
  return `<c:dLbls>${(s.labels || []).map(one).join('')}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${chartTx(size, COL.ink, rtl, true)}${pos ? `<c:dLblPos val="${pos}"/>` : ''}${SHOW}</c:dLbls>`;
}
const strCache = (ref, list) => `<c:strRef><c:f>${ref}</c:f><c:strCache><c:ptCount val="${list.length}"/>${list.map((v, i) => `<c:pt idx="${i}"><c:v>${X(v)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef>`;
const numCache = (ref, list, fmt) => `<c:numRef><c:f>${ref}</c:f><c:numCache><c:formatCode>${X(fmt)}</c:formatCode><c:ptCount val="${list.length}"/>${list.map((v, i) => (v == null || !isFinite(v) ? '' : `<c:pt idx="${i}"><c:v>${+v}</c:v></c:pt>`)).join('')}</c:numCache></c:numRef>`;
function serXml(ch, s, k, rtl) {
  const n = ch.categories.length, colL = colName(k + 1), pie = ch.type === 'pie' || ch.type === 'doughnut';
  const dpt = (s.pointColors || []).map((c, i) => (c ? `<c:dPt><c:idx val="${i}"/>${pie ? '' : '<c:invertIfNegative val="0"/>'}<c:bubble3D val="0"/><c:spPr>${fill(c)}<a:ln w="${pie ? 19050 : 0}">${pie ? fill('FFFFFF') : '<a:noFill/>'}</a:ln></c:spPr></c:dPt>` : '')).join('');
  const pos = ch.type === 'doughnut' ? null : ch.type === 'stacked' ? 'ctr' : ch.type === 'pie' ? 'outEnd' : 'outEnd';
  return `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:tx>${strCache(`Sheet1!$${colL}$1`, [s.name])}</c:tx>` +
    `<c:spPr>${fill(s.color || COL.blue)}<a:ln><a:noFill/></a:ln></c:spPr>${pie ? '' : '<c:invertIfNegative val="0"/>'}${dpt}` +
    `${dLbls(s, pos, rtl, ch.type === 'stacked' ? 10 : 12)}<c:cat>${strCache(`Sheet1!$A$2:$A$${n + 1}`, ch.categories)}</c:cat>` +
    `<c:val>${numCache(`Sheet1!$${colL}$2:$${colL}$${n + 1}`, s.values, ch.numFmt || 'General')}</c:val></c:ser>`;
}
function legendXml(ch, rtl) {
  if (!ch.legend || ch.legend === 'none') return '';
  const pos = ch.legend === 'top' ? 't' : rtl ? 'l' : 'r';
  return `<c:legend><c:legendPos val="${pos}"/><c:overlay val="0"/>${chartTx(12, COL.soft, rtl)}</c:legend>`;
}
export function chartXml(ch, rtl) {
  const ser = ch.series.map((s, k) => serXml(ch, s, k, rtl)).join('');
  let plot;
  if (ch.type === 'pie') plot = `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`;
  else if (ch.type === 'doughnut') plot = `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="58"/></c:doughnutChart>`;
  else {
    const hor = ch.type !== 'col', stacked = ch.type === 'stacked';
    // horizontal bars: first category on top (category axis reversed, value axis kept at the bottom with crosses=max);
    // right-to-left: values grow leftwards, category labels on the right; vertical columns run right to left
    const catOrient = hor || rtl ? 'maxMin' : 'minMax', valOrient = hor && rtl ? 'maxMin' : 'minMax';
    const scale = `<c:scaling><c:orientation val="${valOrient}"/>${ch.max != null ? `<c:max val="${ch.max}"/>` : ''}${ch.min != null ? `<c:min val="${ch.min}"/>` : ''}</c:scaling>`;
    plot = `<c:barChart><c:barDir val="${hor ? 'bar' : 'col'}"/><c:grouping val="${stacked ? 'percentStacked' : 'clustered'}"/><c:varyColors val="0"/>${ser}` +
      `<c:gapWidth val="${stacked ? 45 : hor ? 55 : 80}"/>${stacked ? '<c:overlap val="100"/>' : ''}<c:axId val="500001"/><c:axId val="500002"/></c:barChart>` +
      `<c:catAx><c:axId val="500001"/><c:scaling><c:orientation val="${catOrient}"/></c:scaling><c:delete val="0"/><c:axPos val="${hor ? (rtl ? 'r' : 'l') : 'b'}"/><c:numFmt formatCode="General" sourceLinked="1"/>` +
      `<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln w="9525">${fill(COL.axis)}</a:ln></c:spPr>${chartTx(12, COL.soft, rtl)}` +
      `<c:crossAx val="500002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
      `<c:valAx><c:axId val="500002"/>${scale}<c:delete val="0"/><c:axPos val="${hor ? 'b' : rtl ? 'r' : 'l'}"/><c:majorGridlines><c:spPr><a:ln w="9525">${fill(COL.grid)}</a:ln></c:spPr></c:majorGridlines>` +
      `<c:numFmt formatCode="${X(stacked ? '0%' : ch.axisFmt || ch.numFmt || 'General')}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${chartTx(10, COL.muted, false)}` +
      `<c:crossAx val="500001"/><c:crosses val="${hor ? 'max' : 'autoZero'}"/><c:crossBetween val="between"/>${ch.majorUnit ? `<c:majorUnit val="${ch.majorUnit}"/>` : stacked ? '<c:majorUnit val="0.25"/>' : ''}</c:valAx>`;
  }
  return HEAD + `<c:chartSpace ${NS_C}><c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/>` +
    `<c:plotArea><c:layout/>${plot}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>${legendXml(ch, rtl)}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${chartTx(12, COL.soft, rtl)}<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
}
// the chart's data as an editable workbook (Sheet1: categories in A, one column per series)
export function chartWorkbook(ch) {
  const pct = ch.numFmt === '0%';
  const rows = [[{ v: '', s: XS.head }, ...ch.series.map(s => ({ v: s.name, s: XS.head }))]]
    .concat(ch.categories.map((c, i) => [{ v: c, s: XS.body }, ...ch.series.map(s => ({ v: s.values[i] == null ? '' : s.values[i], s: pct ? XS.pct : XS.num }))]));
  return buildXlsx([{ name: 'Sheet1', rows, cols: [48, ...ch.series.map(() => 16)] }], { title: 'Chart data' });
}

// ── tables ──
function tableXml(t, box, rtl, id) {
  const nCols = t.head.length, nRows = t.rows.length + 1;
  const firstFrac = t.firstColFrac || (nCols > 3 ? 0.36 : 0.6);
  const widths = [Math.round(box.cx * firstFrac)].concat(Array(nCols - 1).fill(Math.round(box.cx * (1 - firstFrac) / Math.max(1, nCols - 1))));
  const size = nRows <= 11 ? 12 : nRows <= 17 ? 10 : 9;
  // the header may wrap (long answer labels): reserve its height first, the body rows share the rest
  const headLines = Math.min(3, Math.max(1, ...t.head.slice(1).map(h => Math.ceil(String(h).length * size * 0.55 * 12700 / Math.max(1, widths[1] - 182880)))));
  const headH = Math.round(headLines * size * 1.25 * 12700 + 73152);
  const rowH = Math.min(Math.round(0.42 * IN), Math.floor((box.cy - headH) / Math.max(1, nRows - 1)));
  const ln = (tag, c, w = 9525) => (c ? `<a:${tag} w="${w}" cap="flat" cmpd="sng" algn="ctr">${fill(c)}</a:${tag}>` : `<a:${tag} w="0"><a:noFill/></a:${tag}>`);
  const cell = (text, j, o) => {
    const p = para(text, { size, bold: o.bold, color: o.color || COL.ink, align: j === 0 ? 'start' : 'ctr' }, rtl);
    const border = t.heat ? ln('lnL', 'FFFFFF', 19050) + ln('lnR', 'FFFFFF', 19050) + ln('lnT', 'FFFFFF', 19050) + ln('lnB', o.head ? COL.axis : 'FFFFFF', 19050)
      : ln('lnL', null) + ln('lnR', null) + ln('lnT', null) + ln('lnB', o.head ? COL.axis : COL.grid);
    return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${p}</a:txBody><a:tcPr marL="91440" marR="91440" marT="18288" marB="18288" anchor="ctr">${border}${o.fill ? fill(o.fill) : '<a:noFill/>'}</a:tcPr></a:tc>`;
  };
  const tr = (cells, h) => `<a:tr h="${h}">${cells.join('')}</a:tr>`;
  const head = tr(t.head.map((h, j) => cell(h, j, { head: true, bold: true, color: COL.muted })), headH);
  const body = t.rows.map((r, i) => tr(r.map((v, j) => cell(v, j, { fill: t.fills && t.fills[i] && t.fills[i][j], color: t.colors && t.colors[i] && t.colors[i][j], bold: j > 0 && !t.heat })), rowH)).join('');
  const h = headH + rowH * (nRows - 1);
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${widths.reduce((a, b) => a + b, 0)}" cy="${h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
    `<a:tbl><a:tblPr firstRow="1"${rtl ? ' rtl="1"' : ''}/><a:tblGrid>${widths.map(w => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>${head}${body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

// ── slides ──
const slideHead = `<p:sld ${NS_P}><p:cSld><p:spTree>${grpHead}`;
const slideTail = '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
function titleSlideXml(s, rtl) {
  return HEAD + slideHead +
    sp(2, 'Title 1', TITLE_BOX.title, para(s.title, { size: 36, bold: true, color: COL.ink }, rtl), { ph: ' type="ctrTitle"', anchor: 'b' }) +
    sp(3, 'Subtitle 2', TITLE_BOX.lines, (s.lines || []).map((l, i) => para(l, { size: i ? 14 : 18, color: i ? COL.muted : COL.soft, bold: !i }, rtl)).join('') || para(''), { ph: ' type="subTitle" idx="1"' }) +
    slideTail;
}
function contentSlideXml(s, rtl, no, rels) {
  let body = '', id = 4;
  const C = BOX.content;
  if (s.chart) {
    body = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Chart ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${C.x}" y="${C.y}"/><a:ext cx="${C.cx}" cy="${C.cy}"/></p:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rels.chart}"/></a:graphicData></a:graphic></p:graphicFrame>`;
  } else if (s.table) body = tableXml(s.table, C, rtl, id);
  else if (s.image) {
    const w = s.image.w || 1920, h = s.image.h || 1080, k = Math.min(C.cx / w, C.cy / h), cx = Math.round(w * k), cy = Math.round(h * k);
    body = `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}" descr="${X(s.image.alt || s.title || '')}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
      `<p:blipFill><a:blip r:embed="${rels.image}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${C.x + Math.round((C.cx - cx) / 2)}" y="${C.y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  } else body = sp(id, 'Message', C, para(s.message || '', { size: 18, color: COL.muted, align: 'ctr' }, rtl), { txBox: true, anchor: 'ctr' });
  return HEAD + slideHead +
    sp(2, 'Title 1', BOX.title, para(s.title, { size: 24, bold: true, color: COL.ink }, rtl), { ph: ' type="title"', anchor: 'b' }) +
    sp(3, 'Subtitle 2', BOX.sub, s.sub ? para(s.sub, { size: 12, color: COL.muted }, rtl) : para(''), { txBox: true }) +
    body +
    sp(5, 'Footer 4', mirror(BOX.footer, rtl), para(s.footer || '', { size: 9, color: COL.muted }, rtl), { ph: ' type="ftr" sz="quarter" idx="11"' }) +
    sp(6, 'Slide Number 5', mirror(BOX.num, rtl), `<a:p><a:pPr algn="${rtl ? 'l' : 'r'}"/><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">${rPr({ size: 9, color: COL.muted }, false)}<a:t>${no}</a:t></a:fld>${rPr({ size: 9, color: COL.muted }, false, 'a:endParaRPr')}</a:p>`, { ph: ' type="sldNum" sz="quarter" idx="12"' }) +
    slideTail;
}
const rels = list => HEAD + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`;

export function buildPptx(deck) {
  const rtl = deck.lang === 'ar', files = [], over = [];
  const add = (name, data, ct) => { files.push({ name, data }); if (ct) over.push([`/${name}`, ct]); };
  const slides = deck.slides || [];
  add('ppt/theme/theme1.xml', themeXml('SAI Survey'), CT('theme+xml'));
  add('ppt/theme/theme2.xml', themeXml('SAI Survey Notes'), CT('theme+xml'));
  add('ppt/slideMasters/slideMaster1.xml', masterXml(LAYOUTS.length), CT('presentationml.slideMaster+xml'));
  add('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels(LAYOUTS.map((_, i) => [`rId${i + 1}`, REL('slideLayout'), `../slideLayouts/slideLayout${i + 1}.xml`]).concat([[`rId${LAYOUTS.length + 1}`, REL('theme'), '../theme/theme1.xml']])));
  LAYOUTS.forEach((L, i) => {
    add(`ppt/slideLayouts/slideLayout${i + 1}.xml`, layoutXml(L), CT('presentationml.slideLayout+xml'));
    add(`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`, rels([['rId1', REL('slideMaster'), '../slideMasters/slideMaster1.xml']]));
  });
  add('ppt/notesMasters/notesMaster1.xml', notesMasterXml(), CT('presentationml.notesMaster+xml'));
  add('ppt/notesMasters/_rels/notesMaster1.xml.rels', rels([['rId1', REL('theme'), '../theme/theme2.xml']]));
  let nChart = 0, nImage = 0;
  slides.forEach((s, i) => {
    const n = i + 1, layout = (s.kind === 'title' ? 1 : 2) + (rtl ? 2 : 0);
    const R = [['rId1', REL('slideLayout'), `../slideLayouts/slideLayout${layout}.xml`], ['rId2', REL('notesSlide'), `../notesSlides/notesSlide${n}.xml`]], ids = {};
    if (s.chart) {
      const c = ++nChart; ids.chart = 'rId3'; R.push(['rId3', REL('chart'), `../charts/chart${c}.xml`]);
      const ch = s.chart;
      add(`ppt/charts/chart${c}.xml`, chartXml(ch, rtl), CT('drawingml.chart+xml'));
      add(`ppt/charts/_rels/chart${c}.xml.rels`, rels([['rId1', REL('package'), `../embeddings/Microsoft_Excel_Worksheet${c}.xlsx`]]));
      add(`ppt/embeddings/Microsoft_Excel_Worksheet${c}.xlsx`, chartWorkbook(ch));
    }
    if (s.image) { const m = ++nImage; ids.image = 'rId3'; R.push(['rId3', REL('image'), `../media/image${m}.png`]); add(`ppt/media/image${m}.png`, s.image.png); }
    add(`ppt/slides/slide${n}.xml`, s.kind === 'title' ? titleSlideXml(s, rtl) : contentSlideXml(s, rtl, n, ids), CT('presentationml.slide+xml'));
    add(`ppt/slides/_rels/slide${n}.xml.rels`, rels(R));
    add(`ppt/notesSlides/notesSlide${n}.xml`, notesSlideXml(s.notes, rtl), CT('presentationml.notesSlide+xml'));
    add(`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`, rels([['rId1', REL('notesMaster'), '../notesMasters/notesMaster1.xml'], ['rId2', REL('slide'), `../slides/slide${n}.xml`]]));
  });
  const base = slides.length;
  add('ppt/presentation.xml', HEAD + `<p:presentation ${NS_P} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
    `<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst><p:sldIdLst>${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${10 + i}"/>`).join('')}</p:sldIdLst>` +
    `<p:sldSz cx="${SLIDE.cx}" cy="${SLIDE.cy}"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle>${lvl('lvl1pPr', 1800, ' marL="0" algn="l"')}</p:defaultTextStyle></p:presentation>`,
    CT('presentationml.presentation.main+xml'));
  add('ppt/_rels/presentation.xml.rels', rels([['rId1', REL('slideMaster'), 'slideMasters/slideMaster1.xml'], ['rId2', REL('notesMaster'), 'notesMasters/notesMaster1.xml'],
    ['rId3', REL('theme'), 'theme/theme1.xml'], ['rId4', REL('presProps'), 'presProps.xml'], ['rId5', REL('viewProps'), 'viewProps.xml'], ['rId6', REL('tableStyles'), 'tableStyles.xml']]
    .concat(slides.map((_, i) => [`rId${10 + i}`, REL('slide'), `slides/slide${i + 1}.xml`]))));
  add('ppt/presProps.xml', HEAD + `<p:presentationPr ${NS_P}/>`, CT('presentationml.presProps+xml'));
  add('ppt/viewProps.xml', HEAD + `<p:viewPr ${NS_P}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`, CT('presentationml.viewProps+xml'));
  add('ppt/tableStyles.xml', HEAD + '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>', CT('presentationml.tableStyles+xml'));
  add('docProps/core.xml', HEAD + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${X(deck.title || 'Survey results')}</dc:title><dc:creator>SAI Egypt Survey Platform</dc:creator>${deck.created ? `<dcterms:created xsi:type="dcterms:W3CDTF">${X(deck.created)}</dcterms:created>` : ''}</cp:coreProperties>`, 'application/vnd.openxmlformats-package.core-properties+xml');
  add('docProps/app.xml', HEAD + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>SAI Egypt Survey Platform</Application><PresentationFormat>Widescreen</PresentationFormat><Slides>${base}</Slides><Notes>${base}</Notes></Properties>`, CT('extended-properties+xml'));
  add('_rels/.rels', rels([['rId1', REL('officeDocument'), 'ppt/presentation.xml'], ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'], ['rId3', REL('extended-properties'), 'docProps/app.xml']]));
  const types = HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    `<Default Extension="png" ContentType="image/png"/><Default Extension="xlsx" ContentType="${CT('spreadsheetml.sheet')}"/>${over.map(([p, c]) => `<Override PartName="${p}" ContentType="${c}"/>`).join('')}</Types>`;
  return zip([{ name: '[Content_Types].xml', data: types }].concat(files));
}
