/**
 * The stage 2 and 3 layout cases: each construct at least twice, plus combinations. Used by the draw-list snapshots, the
 * PNG goldens and the MathML review sheet, so all three show the same equations.
 */
const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const r = (t: string, sty?: string) => `<m:r>${sty ? `<m:rPr><m:sty m:val="${sty}"/></m:rPr>` : ''}<m:t xml:space="preserve">${t}</m:t></m:r>`
const f = (n: string, d: string, type?: string) => `<m:f>${type ? `<m:fPr><m:type m:val="${type}"/></m:fPr>` : ''}<m:num>${n}</m:num><m:den>${d}</m:den></m:f>`
const sup = (b: string, s: string) => `<m:sSup><m:e>${b}</m:e><m:sup>${s}</m:sup></m:sSup>`
const sub = (b: string, s: string) => `<m:sSub><m:e>${b}</m:e><m:sub>${s}</m:sub></m:sSub>`
const subSup = (b: string, lo: string, hi: string) => `<m:sSubSup><m:e>${b}</m:e><m:sub>${lo}</m:sub><m:sup>${hi}</m:sup></m:sSubSup>`
const rad = (b: string, deg = '') => `<m:rad>${deg ? '' : '<m:radPr><m:degHide/></m:radPr>'}<m:deg>${deg}</m:deg><m:e>${b}</m:e></m:rad>`
const d = (items: string[], pr = '') => `<m:d>${pr ? `<m:dPr>${pr}</m:dPr>` : ''}${items.map(i => `<m:e>${i}</m:e>`).join('')}</m:d>`
const nary = (chr: string, lo: string, hi: string, base: string, pr = '') =>
  `<m:nary><m:naryPr><m:chr m:val="${chr}"/>${pr}</m:naryPr><m:sub>${lo}</m:sub><m:sup>${hi}</m:sup><m:e>${base}</m:e></m:nary>`
const func = (name: string, arg: string) => `<m:func><m:fName>${name}</m:fName><m:e>${arg}</m:e></m:func>`
const acc = (b: string, chr?: string) => `<m:acc>${chr ? `<m:accPr><m:chr m:val="${chr}"/></m:accPr>` : ''}<m:e>${b}</m:e></m:acc>`
const bar = (b: string, pos: string) => `<m:bar><m:barPr><m:pos m:val="${pos}"/></m:barPr><m:e>${b}</m:e></m:bar>`
const limLow = (b: string, lim: string) => `<m:limLow><m:e>${b}</m:e><m:lim>${lim}</m:lim></m:limLow>`
const limUpp = (b: string, lim: string) => `<m:limUpp><m:e>${b}</m:e><m:lim>${lim}</m:lim></m:limUpp>`
const phant = (b: string, pr = '') => `<m:phant>${pr ? `<m:phantPr>${pr}</m:phantPr>` : ''}<m:e>${b}</m:e></m:phant>`
const box = (b: string, pr = '') => `<m:box>${pr ? `<m:boxPr>${pr}</m:boxPr>` : ''}<m:e>${b}</m:e></m:box>`
const border = (b: string, pr = '') => `<m:borderBox>${pr ? `<m:borderBoxPr>${pr}</m:borderBoxPr>` : ''}<m:e>${b}</m:e></m:borderBox>`
const groupChr = (b: string, pr = '') => `<m:groupChr>${pr ? `<m:groupChrPr>${pr}</m:groupChrPr>` : ''}<m:e>${b}</m:e></m:groupChr>`
const sPre = (lo: string, hi: string, b: string) => `<m:sPre><m:sub>${lo}</m:sub><m:sup>${hi}</m:sup><m:e>${b}</m:e></m:sPre>`
const mat = (rows: string[][], pr = '') => `<m:m>${pr ? `<m:mPr>${pr}</m:mPr>` : ''}${rows.map(row => `<m:mr>${row.map(c => `<m:e>${c}</m:e>`).join('')}</m:mr>`).join('')}</m:m>`
const eqArr = (rows: string[]) => `<m:eqArr>${rows.map(row => `<m:e>${row}</m:e>`).join('')}</m:eqArr>`
const alnRun = (t: string) => `<m:r><m:rPr><m:aln/></m:rPr><m:t>${t}</m:t></m:r>`

/** `widthEm`: lay out with `options.width` = widthEm × the runner's font size, so long display equations break. */
export type LayoutCase = { name: string; omml: string; display?: boolean; widthEm?: number }

const math = (body: string) => `<m:oMath ${NS}>${body}</m:oMath>`

export const LAYOUT_CASES: LayoutCase[] = [
  { name: 'run-italic-and-operators', omml: math(r('a+b=c-d')) },
  { name: 'run-styles', omml: math(`<m:r><m:rPr><m:scr m:val="double-struck"/></m:rPr><m:t>R</m:t></m:r>${r('∈')}<m:r><m:rPr><m:scr m:val="fraktur"/></m:rPr><m:t>g</m:t></m:r>${r('x', 'b')}`) },
  { name: 'run-unary-minus-and-comma', omml: math(r('f(-x,y)')) },
  { name: 'frac-bar-inline', omml: math(f(r('a'), r('b'))) },
  { name: 'frac-bar-display', omml: math(f(r('a+b'), r('c'))), display: true },
  { name: 'frac-nobar', omml: math(f(r('n'), r('k'), 'noBar')), display: true },
  { name: 'frac-skewed', omml: math(f(r('1'), r('2'), 'skw')) },
  { name: 'frac-linear', omml: math(f(r('a'), r('b'), 'lin')) },
  { name: 'frac-nested', omml: math(f(f(r('1'), r('x')), f(r('1'), r('y')))), display: true },
  { name: 'sup', omml: math(sup(r('x'), r('2'))) },
  { name: 'sub', omml: math(sub(r('a'), r('i'))) },
  { name: 'subsup', omml: math(subSup(r('x'), r('i'), r('2'))) },
  { name: 'sup-italic-base', omml: math(sup(r('f'), r('n'))) },
  { name: 'sup-nested', omml: math(sup(r('e'), sup(r('x'), r('2')))) },
  { name: 'rad-square', omml: math(rad(r('x'))) },
  { name: 'rad-degree', omml: math(rad(r('x'), r('3'))) },
  { name: 'rad-tall', omml: math(rad(f(r('a'), r('b')))), display: true },
  { name: 'delim-parens', omml: math(d([r('a+b')])) },
  { name: 'delim-tall', omml: math(d([f(r('a'), r('b'))])), display: true },
  { name: 'delim-brackets-sep', omml: math(d([r('a'), r('b')], '<m:begChr m:val="["/><m:sepChr m:val=","/><m:endChr m:val="]"/>')) },
  { name: 'delim-one-sided', omml: math(d([f(r('a'), r('b'))], '<m:begChr m:val=""/><m:endChr m:val="|"/>')), display: true },
  { name: 'delim-nogrow', omml: math(d([f(r('a'), r('b'))], '<m:grow m:val="0"/>')), display: true },
  { name: 'nary-sum-display', omml: math(nary('∑', r('i=1'), r('n'), r('i'))), display: true },
  { name: 'nary-sum-inline', omml: math(nary('∑', r('i=1'), r('n'), r('i'))) },
  { name: 'nary-int', omml: math(nary('∫', r('0'), r('1'), r('f(x)dx'))), display: true },
  { name: 'nary-int-undovr', omml: math(nary('∫', r('0'), r('1'), r('x'), '<m:limLoc m:val="undOvr"/>')), display: true },
  { name: 'nary-grow', omml: math(nary('∫', r('a'), r('b'), f(r('1'), r('x')), '<m:grow/>')), display: true },
  { name: 'func-sin', omml: math(func(r('sin'), r('θ'))) },
  { name: 'func-paren', omml: math(func(r('log'), d([r('x')]))) },
  { name: 'func-lim', omml: math(func(limLow(r('lim'), r('n→∞')), sub(r('a'), r('n')))), display: true },
  { name: 'limupp', omml: math(limUpp(r('x'), r('def'))) },
  { name: 'acc-hat', omml: math(acc(r('x'))) },
  { name: 'acc-tilde-wide', omml: math(acc(r('abc'), '̃')) },
  { name: 'acc-dot-tall', omml: math(acc(r('A'), '̇')) },
  { name: 'bar-top', omml: math(bar(r('z'), 'top')) },
  { name: 'bar-bot', omml: math(bar(r('xy'), 'bot')) },
  { name: 'combo-quadratic', omml: math(`${r('x=')}${f(`${r('-b±')}${rad(`${sup(r('b'), r('2'))}${r('-4ac')}`)}`, r('2a'))}`), display: true },
  { name: 'combo-sum-frac', omml: math(nary('∑', r('k=0'), r('∞'), f(sup(r('x'), r('k')), `${r('k')}${r('!')}`))), display: true },
  { name: 'combo-script-on-delim', omml: math(sup(d([r('a+b')]), r('2'))) },
  { name: 'combo-accent-on-script', omml: math(acc(sub(r('x'), r('i')))) },
  { name: 'combo-frac-in-script', omml: math(sup(r('e'), f(r('1'), r('x')))) },
  { name: 'run-literal', omml: math(`${r('a+b')}<m:r><m:rPr><m:lit/></m:rPr><m:t>a+b</m:t></m:r>`) },
  { name: 'kern-sub-tuck', omml: math(sub(r('P'), r('j'))) },
  { name: 'kern-sup-descender', omml: math(sup(r('A', 'p'), r('y'))) },
  // Stage 3.
  { name: 'phant-hidden', omml: math(`${r('a')}${phant(r('xyz'), '<m:show m:val="0"/>')}${r('b')}`) },
  { name: 'phant-zero-wid', omml: math(`${r('a')}${phant(r('Q'), '<m:zeroWid/>')}${r('b')}`) },
  { name: 'box-opemu', omml: math(`${r('a')}${box(r('=='), '<m:opEmu/>')}${r('b')}`) },
  { name: 'box-diff', omml: math(`${r('f')}${box(r('dx'), '<m:diff/>')}`) },
  { name: 'border-box', omml: math(border(r('E=mc'))) },
  { name: 'border-box-strikes', omml: math(border(r('x+y'), '<m:strikeBLTR/><m:strikeH/>')) },
  { name: 'groupchr-under', omml: math(groupChr(r('a+b+c'))), display: true },
  { name: 'groupchr-over-top', omml: math(groupChr(r('a+b+c'), '<m:chr m:val="⏞"/><m:pos m:val="top"/><m:vertJc m:val="bot"/>')), display: true },
  { name: 'spre', omml: math(sPre(r('1'), r('14'), r('C', 'p'))) },
  { name: 'matrix-2x2', omml: math(mat([[r('a'), r('b')], [r('c'), r('d')]])) },
  { name: 'matrix-3x3-left', omml: math(mat([[r('1'), r('0'), r('0')], [r('0'), r('100'), r('0')], [r('0'), r('0'), r('1')]], '<m:mcs><m:mc><m:mcPr><m:count m:val="3"/><m:mcJc m:val="left"/></m:mcPr></m:mc></m:mcs>')) },
  { name: 'matrix-paren', omml: math(d([mat([[r('a'), r('b')], [r('c'), r('d')]])])), display: true },
  { name: 'matrix-cases', omml: math(`${r('f=')}${d([mat([[r('1'), r('x>0')], [r('0'), r('x≤0')]], '<m:mcs><m:mc><m:mcPr><m:count m:val="2"/><m:mcJc m:val="left"/></m:mcPr></m:mc></m:mcs>')], '<m:begChr m:val="{"/><m:endChr m:val=""/>')}`), display: true },
  { name: 'eqarr-aligned', omml: math(eqArr([`${r('x')}${alnRun('=1+2')}`, `${r('xyz')}${alnRun('=3')}`])), display: true },
  { name: 'break-display', omml: math(r('a+b+c+d+e+f+g+h+i+j')), display: true, widthEm: 5 },
]
