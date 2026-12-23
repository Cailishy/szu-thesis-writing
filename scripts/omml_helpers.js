// Reusable OOXML Math (OMML) builder helpers for Microsoft Word & WPS Office.
// Renders native Cambria Math equations and inline symbols with zero raw LaTeX.

function esc(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// Math run: 'i' italic (default for variables), 'p' plain/upright (operators/functions/Chinese),
// 'b' bold, 'bi' bold-italic. sz is half-points (22 = 11pt, 21 = 五号/10.5pt, 24 = 小四/12pt).
function r(text, style = 'i', sz = 22) {
  const mPr = style === 'p' ? '<m:rPr><m:sty m:val="p"/></m:rPr>'
            : style === 'b' ? '<m:rPr><m:sty m:val="b"/></m:rPr>'
            : style === 'bi' ? '<m:rPr><m:sty m:val="bi"/></m:rPr>'
            : '';
  const rPr = `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:eastAsia="宋体" w:cs="Cambria Math"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr>`;
  return `<m:r>${mPr}${rPr}<m:t xml:space="preserve">${esc(text)}</m:t></m:r>`;
}

const op = (s, sz = 22) => r(s, 'p', sz);
const fn = (s, sz = 22) => r(s, 'p', sz);
const cn = (s, sz = 22) => r(s, 'p', sz);

const sub = (base, s) => `<m:sSub><m:e>${base}</m:e><m:sub>${s}</m:sub></m:sSub>`;
const sup = (base, p) => `<m:sSup><m:e>${base}</m:e><m:sup>${p}</m:sup></m:sSup>`;
const subsup = (base, s, p) => `<m:sSubSup><m:e>${base}</m:e><m:sub>${s}</m:sub><m:sup>${p}</m:sup></m:sSubSup>`;
const frac = (num, den) => `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
const rad = (expr) => `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${expr}</m:e></m:rad>`;
const delim = (expr, beg = '(', end = ')') =>
  `<m:d><m:dPr><m:begChr m:val="${esc(beg)}"/><m:endChr m:val="${esc(end)}"/></m:dPr><m:e>${expr}</m:e></m:d>`;
const acc = (base, chr) => `<m:acc><m:accPr><m:chr m:val="${esc(chr)}"/></m:accPr><m:e>${base}</m:e></m:acc>`;
const tilde = (ch, sz = 22) => acc(r(ch, 'i', sz), '̃');
const hat = (ch, sz = 22) => acc(r(ch, 'i', sz), '̂');
const bar = (ch, sz = 22) => acc(r(ch, 'i', sz), '̄');

function sum(lower, upper, body) {
  const supHide = upper ? '' : '<m:supHide m:val="1"/>';
  return `<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/>${supHide}</m:naryPr><m:sub>${lower}</m:sub><m:sup>${upper || ''}</m:sup><m:e>${body}</m:e></m:nary>`;
}

function cases(rows) {
  // rows: array of [exprXml, condXml]
  const mrs = rows.map(([e1, e2]) => `<m:mr><m:e>${e1}</m:e><m:e>${e2}</m:e></m:mr>`).join('');
  const matrix = `<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="2"/><m:mcJc m:val="left"/></m:mcPr></m:mc></m:mcs></m:mPr>${mrs}</m:m>`;
  return `<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e>${matrix}</m:e></m:d>`;
}

const displayMath = (inner) => `<m:oMathPara><m:oMath>${inner}</m:oMath></m:oMathPara>`;
const inlineMath = (inner) => `<m:oMath>${inner}</m:oMath>`;

module.exports = {
  esc, r, op, fn, cn, sub, sup, subsup, frac, rad, delim, acc, tilde, hat, bar, sum, cases,
  displayMath, inlineMath
};
