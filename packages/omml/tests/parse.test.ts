import { describe, expect, it } from 'vitest'
import { DEFAULT_MATH_SETTINGS, parse, parseMathSettings, type MathNode, type MathRow, type MathTree, type RunStyle } from '../src/index'
import { M_NS, W_NS } from '../src/xml/names'
import { readXml } from '../src/xml/read'

const STYLE: RunStyle = { scr: 'roman', nor: false, lit: false, aln: false }

function tree(xml: string): MathTree {
  const result = parse(xml)
  if ('refused' in result) throw new Error(`refused: ${result.reason} ${result.detail}`)
  return result
}

/** The single equation's row for `<m:oMath>body</m:oMath>`. */
function row(body: string): MathRow {
  return tree(`<m:oMath>${body}</m:oMath>`).equations[0]
}

function node(body: string): MathNode {
  const nodes = row(body)
  expect(nodes.length).toBe(1)
  return nodes[0]
}

function reason(xml: string): string {
  const result = parse(xml)
  if (!('refused' in result)) throw new Error('expected a refusal')
  return result.reason
}

const inMath = (body: string) => reason(`<m:oMath>${body}</m:oMath>`)
const r = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`
const run = (text: string): MathNode => ({ kind: 'run', text, style: STYLE })
const pr = (name: string, props: string) => `<m:${name}>${props}</m:${name}>`
const val = (name: string, value?: string) => (value === undefined ? `<m:${name}/>` : `<m:${name} m:val="${value}"/>`)

describe('parse: one test per construct', () => {
  it('run', () => {
    expect(row(r('x+1'))).toEqual([run('x+1')])
  })

  it('frac', () => {
    expect(node(`<m:f><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>`)).toEqual({ kind: 'frac', type: 'bar', num: [run('a')], den: [run('b')] })
  })

  it('sSup', () => {
    expect(node(`<m:sSup><m:e>${r('x')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>`)).toEqual({ kind: 'sSup', base: [run('x')], sup: [run('2')] })
  })

  it('sSub', () => {
    expect(node(`<m:sSub><m:e>${r('x')}</m:e><m:sub>${r('i')}</m:sub></m:sSub>`)).toEqual({ kind: 'sSub', base: [run('x')], sub: [run('i')] })
  })

  it('sSubSup keeps sub and sup in their slots', () => {
    expect(node(`<m:sSubSup><m:e>${r('x')}</m:e><m:sub>${r('i')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>`))
      .toEqual({ kind: 'sSubSup', alnScr: false, base: [run('x')], sub: [run('i')], sup: [run('2')] })
    // Slots are read by name, not position.
    expect(node(`<m:sSubSup><m:sup>${r('2')}</m:sup><m:e>${r('x')}</m:e><m:sub>${r('i')}</m:sub></m:sSubSup>`))
      .toEqual({ kind: 'sSubSup', alnScr: false, base: [run('x')], sub: [run('i')], sup: [run('2')] })
  })

  it('sPre', () => {
    expect(node(`<m:sPre><m:sub>${r('a')}</m:sub><m:sup>${r('b')}</m:sup><m:e>${r('X')}</m:e></m:sPre>`))
      .toEqual({ kind: 'sPre', sub: [run('a')], sup: [run('b')], base: [run('X')] })
  })

  it('rad', () => {
    expect(node(`<m:rad><m:deg>${r('3')}</m:deg><m:e>${r('x')}</m:e></m:rad>`)).toEqual({ kind: 'rad', degHide: false, deg: [run('3')], base: [run('x')] })
  })

  it('d with three m:e gives three items', () => {
    expect(node(`<m:d><m:e>${r('a')}</m:e><m:e>${r('b')}</m:e><m:e>${r('c')}</m:e></m:d>`))
      .toEqual({ kind: 'd', begChr: '(', sepChr: '|', endChr: ')', grow: true, shp: 'centered', items: [[run('a')], [run('b')], [run('c')]] })
  })

  it('nary', () => {
    expect(node(`<m:nary><m:sub>${r('i')}</m:sub><m:sup>${r('n')}</m:sup><m:e>${r('x')}</m:e></m:nary>`))
      .toEqual({ kind: 'nary', chr: '∫', limLoc: undefined, grow: false, subHide: false, supHide: false, sub: [run('i')], sup: [run('n')], base: [run('x')] })
  })

  it('func', () => {
    expect(node(`<m:func><m:fName>${r('sin')}</m:fName><m:e>${r('θ')}</m:e></m:func>`)).toEqual({ kind: 'func', name: [run('sin')], base: [run('θ')] })
  })

  it('acc', () => {
    expect(node(`<m:acc><m:e>${r('x')}</m:e></m:acc>`)).toEqual({ kind: 'acc', chr: '̂', base: [run('x')] })
  })

  it('bar', () => {
    expect(node(`<m:bar><m:barPr>${val('pos', 'top')}</m:barPr><m:e>${r('x')}</m:e></m:bar>`)).toEqual({ kind: 'bar', pos: 'top', base: [run('x')] })
  })

  it('box', () => {
    expect(node(`<m:box><m:boxPr>${val('opEmu', '1')}<m:brk m:alnAt="2"/></m:boxPr><m:e>${r('==')}</m:e></m:box>`))
      .toEqual({ kind: 'box', opEmu: true, noBreak: false, diff: false, aln: false, brk: { alnAt: 2 }, base: [run('==')] })
  })

  it('borderBox', () => {
    expect(node(`<m:borderBox><m:borderBoxPr>${val('hideTop')}${val('strikeBLTR', 'on')}</m:borderBoxPr><m:e>${r('x')}</m:e></m:borderBox>`))
      .toEqual({ kind: 'borderBox', hideTop: true, hideBot: false, hideLeft: false, hideRight: false, strikeH: false, strikeV: false, strikeBLTR: true, strikeTLBR: false, base: [run('x')] })
  })

  it('groupChr', () => {
    expect(node(`<m:groupChr><m:groupChrPr>${val('chr', '⏞')}${val('pos', 'top')}${val('vertJc', 'bot')}</m:groupChrPr><m:e>${r('a')}</m:e></m:groupChr>`))
      .toEqual({ kind: 'groupChr', chr: '⏞', pos: 'top', vertJc: 'bot', base: [run('a')] })
  })

  it('limLow', () => {
    expect(node(`<m:limLow><m:e>${r('lim')}</m:e><m:lim>${r('n→∞')}</m:lim></m:limLow>`)).toEqual({ kind: 'limLow', base: [run('lim')], lim: [run('n→∞')] })
  })

  it('limUpp', () => {
    expect(node(`<m:limUpp><m:e>${r('a')}</m:e><m:lim>${r('b')}</m:lim></m:limUpp>`)).toEqual({ kind: 'limUpp', base: [run('a')], lim: [run('b')] })
  })

  it('m (matrix) with column properties', () => {
    const mPr = `<m:mPr>${val('baseJc', 'top')}${val('plcHide')}${val('rSp', '4')}<m:mcs><m:mc><m:mcPr>${val('count', '2')}${val('mcJc', 'left')}</m:mcPr></m:mc></m:mcs></m:mPr>`
    expect(node(`<m:m>${mPr}<m:mr><m:e>${r('1')}</m:e><m:e>${r('0')}</m:e></m:mr><m:mr><m:e>${r('0')}</m:e><m:e>${r('1')}</m:e></m:mr></m:m>`)).toEqual({
      kind: 'm', baseJc: 'top', plcHide: true, rSpRule: 0, rSp: 4, cGpRule: 0, cGp: 0, cSp: 0,
      columns: [{ count: 2, mcJc: 'left' }],
      rows: [[[run('1')], [run('0')]], [[run('0')], [run('1')]]],
    })
  })

  it('eqArr', () => {
    expect(node(`<m:eqArr><m:e>${r('a=1')}</m:e><m:e>${r('b=2')}</m:e></m:eqArr>`))
      .toEqual({ kind: 'eqArr', baseJc: 'center', maxDist: false, objDist: false, rSpRule: 0, rSp: 0, rows: [[run('a=1')], [run('b=2')]] })
  })

  it('phant', () => {
    expect(node(`<m:phant><m:phantPr>${val('show', '0')}${val('zeroWid')}</m:phantPr><m:e>${r('x')}</m:e></m:phant>`))
      .toEqual({ kind: 'phant', show: false, zeroWid: true, zeroAsc: false, zeroDesc: false, transp: false, base: [run('x')] })
  })

  it('oMathPara holds one equation per oMath and its jc', () => {
    expect(tree(`<m:oMathPara><m:oMathParaPr>${val('jc', 'left')}</m:oMathParaPr><m:oMath>${r('a')}</m:oMath><m:oMath>${r('b')}</m:oMath></m:oMathPara>`))
      .toEqual({ kind: 'oMathPara', jc: 'left', equations: [[run('a')], [run('b')]] })
  })

  it('an empty m:e is a placeholder, not a refusal', () => {
    expect(node(`<m:f><m:num/><m:den>${r('b')}</m:den></m:f>`)).toEqual({ kind: 'frac', type: 'bar', num: [], den: [run('b')] })
  })

  it('reads a browser-DOM-shaped node as well as a string', () => {
    const element = readXml(`<m:oMath>${r('x')}</m:oMath>`)
    if ('refused' in element) throw new Error('read failed')
    expect(parse(element)).toEqual({ kind: 'oMath', equations: [[run('x')]] })
  })
})

describe('parse: ECMA-376 Part 1 §22.1.2 defaults', () => {
  const frac = (props: string) => node(`<m:f>${props}<m:num/><m:den/></m:f>`) as Extract<MathNode, { kind: 'frac' }>
  const d = (props: string) => node(`<m:d>${props}<m:e/></m:d>`) as Extract<MathNode, { kind: 'd' }>
  const nary = (props: string) => node(`<m:nary>${props}<m:sub/><m:sup/><m:e/></m:nary>`) as Extract<MathNode, { kind: 'nary' }>
  const group = (props: string) => node(`<m:groupChr>${props}<m:e/></m:groupChr>`) as Extract<MathNode, { kind: 'groupChr' }>
  const bar = (props: string) => node(`<m:bar>${props}<m:e/></m:bar>`) as Extract<MathNode, { kind: 'bar' }>

  it('§22.1.2.118 frac type defaults to bar', () => {
    expect(frac('').type).toBe('bar')
    expect(frac(pr('fPr', val('type'))).type).toBe('bar')
    expect(frac(pr('fPr', val('type', 'noBar'))).type).toBe('noBar')
  })

  it('§22.1.2.20 acc chr defaults to U+0302; present without val is empty', () => {
    expect((node(`<m:acc><m:e/></m:acc>`) as { chr: string }).chr).toBe('̂')
    expect((node(`<m:acc>${pr('accPr', val('chr'))}<m:e/></m:acc>`) as { chr: string }).chr).toBe('')
  })

  it('§22.1.2.20 nary chr defaults to U+222B', () => {
    expect(nary('').chr).toBe('∫')
    expect(nary(pr('naryPr', val('chr', '∑'))).chr).toBe('∑')
  })

  it('§22.1.2.20 groupChr chr defaults to U+23DF', () => {
    expect(group('').chr).toBe('⏟')
  })

  it('§22.1.2.10, .95, .33 d begChr, sepChr, endChr default to ( | ); present without val is empty', () => {
    expect([d('').begChr, d('').sepChr, d('').endChr]).toEqual(['(', '|', ')'])
    const empty = d(pr('dPr', val('begChr') + val('sepChr') + val('endChr')))
    expect([empty.begChr, empty.sepChr, empty.endChr]).toEqual(['', '', ''])
  })

  it('§22.1.2.84 bar pos defaults to bot', () => {
    expect(bar('').pos).toBe('bot')
    expect(bar(pr('barPr', val('pos'))).pos).toBe('bot')
  })

  it('§22.1.2.84 groupChr pos defaults to bot', () => {
    expect(group('').pos).toBe('bot')
  })

  it('§22.1.2.119 groupChr vertJc defaults to top when absent and bot when present without val', () => {
    expect(group('').vertJc).toBe('top')
    expect(group(pr('groupChrPr', val('vertJc'))).vertJc).toBe('bot')
  })

  it('§22.1.2.43 d grow defaults to on', () => {
    expect(d('').grow).toBe(true)
    expect(d(pr('dPr', val('grow', '0'))).grow).toBe(false)
  })

  it('§22.1.2.43 nary grow defaults to off', () => {
    expect(nary('').grow).toBe(false)
    expect(nary(pr('naryPr', val('grow'))).grow).toBe(true)
  })

  it('§22.1.2.97 d shp defaults to centered', () => {
    expect(d('').shp).toBe('centered')
    expect(d(pr('dPr', val('shp', 'match'))).shp).toBe('match')
  })

  it('§22.1.2.53 nary limLoc absent is undefined (settings decide)', () => {
    expect(nary('').limLoc).toBeUndefined()
    expect(nary(pr('naryPr', val('limLoc', 'subSup'))).limLoc).toBe('subSup')
  })

  it('§22.1.2.51 oMathPara jc absent is undefined (context decides)', () => {
    expect(tree(`<m:oMathPara><m:oMath/></m:oMathPara>`).jc).toBeUndefined()
    expect(tree(`<m:oMath/>`).jc).toBeUndefined()
  })

  it('§22.1.2.9 and §22.1.2.65 matrix baseJc and mcJc default to center', () => {
    const m = node(`<m:m><m:mPr><m:mcs><m:mc><m:mcPr>${val('count', '1')}</m:mcPr></m:mc></m:mcs></m:mPr><m:mr><m:e/></m:mr></m:m>`) as Extract<MathNode, { kind: 'm' }>
    expect(m.baseJc).toBe('center')
    expect(m.columns).toEqual([{ count: 1, mcJc: 'center' }])
  })

  it('§22.1.2.96 phant show defaults to on', () => {
    expect((node(`<m:phant><m:e/></m:phant>`) as { show: boolean }).show).toBe(true)
  })

  it('§22.1.2.4 sSubSup alnScr defaults to off and is on when present without val', () => {
    expect((node(`<m:sSubSup><m:e/><m:sub/><m:sup/></m:sSubSup>`) as { alnScr: boolean }).alnScr).toBe(false)
    expect((node(`<m:sSubSup>${pr('sSubSupPr', val('alnScr'))}<m:e/><m:sub/><m:sup/></m:sSubSup>`) as { alnScr: boolean }).alnScr).toBe(true)
  })
})

describe('parse: on/off properties', () => {
  const degHide = (props: string) => (node(`<m:rad>${props}<m:deg/><m:e/></m:rad>`) as { degHide: boolean }).degHide

  it('absent gives the default, present without val is on, 0/off/false are off, 1/on/true are on', () => {
    expect(degHide('')).toBe(false)
    expect(degHide(pr('radPr', val('degHide')))).toBe(true)
    for (const off of ['0', 'off', 'false']) expect(degHide(pr('radPr', val('degHide', off)))).toBe(false)
    for (const on of ['1', 'on', 'true']) expect(degHide(pr('radPr', val('degHide', on)))).toBe(true)
  })

  it('an on/off value outside ST_OnOff refuses', () => {
    expect(inMath(`<m:rad>${pr('radPr', val('degHide', 'maybe'))}<m:deg/><m:e/></m:rad>`)).toBe('invalid-property')
  })

  it('an enumerated value outside its type refuses', () => {
    expect(inMath(`<m:bar>${pr('barPr', val('pos', 'middle'))}<m:e/></m:bar>`)).toBe('invalid-property')
  })
})

describe('parse: runs', () => {
  it('reads m:t, w:tab, w:sym and w:noBreakHyphen, and drops w:softHyphen', () => {
    expect(row(`<m:r><m:t>a</m:t><w:tab/><w:sym w:font="Symbol" w:char="00D7"/><w:noBreakHyphen/><w:softHyphen/><m:t>b</m:t></m:r>`)).toEqual([run('a\t×‑b')])
  })

  it('keeps whitespace in m:t', () => {
    expect(row(`<m:r><m:t xml:space="preserve"> a </m:t></m:r>`)).toEqual([run(' a ')])
  })

  it('drops tracked deletions and moves away, and reads insertions and moves to', () => {
    expect(row(`${r('a')}<w:del w:id="1">${r('gone')}</w:del><w:moveFrom w:id="2">${r('gone')}</w:moveFrom><w:ins w:id="3">${r('b')}</w:ins><w:moveTo w:id="4">${r('c')}</w:moveTo>`))
      .toEqual([run('a'), run('b'), run('c')])
  })

  it('drops w:delText inside a run', () => {
    expect(row(`<m:r><m:t>a</m:t><w:delText>gone</w:delText></m:r>`)).toEqual([run('a')])
  })

  it('keeps a hidden phantom node with show false', () => {
    expect(node(`<m:phant><m:phantPr>${val('show', 'off')}</m:phantPr><m:e>${r('x')}</m:e></m:phant>`)).toMatchObject({ kind: 'phant', show: false, base: [run('x')] })
  })

  it('reads m:rPr into the run style', () => {
    expect(node(`<m:r><m:rPr>${val('scr', 'double-struck')}${val('sty', 'b')}${val('nor')}${val('lit')}${val('aln')}<m:brk m:alnAt="3"/></m:rPr><m:t>R</m:t></m:r>`))
      .toEqual({ kind: 'run', text: 'R', style: { scr: 'double-struck', sty: 'b', nor: true, lit: true, aln: true, brk: { alnAt: 3 } } })
  })

  it('ignores w:rPr inside a math run', () => {
    expect(row(`<m:r><w:rPr><w:rFonts w:ascii="Cambria Math"/><w:i/></w:rPr><m:t>x</m:t></m:r>`)).toEqual([run('x')])
  })

  it('reads w:rPr of an embedded w:r into word', () => {
    expect(node(`<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:i w:val="0"/><w:sz w:val="24"/><w:color w:val="FF0000"/></w:rPr><w:t>if</w:t></w:r>`))
      .toEqual({ kind: 'run', text: 'if', style: STYLE, word: { font: 'Arial', bold: true, italic: false, sizeHalfPt: 24, color: 'FF0000' } })
  })

  it('an embedded w:r without w:rPr has empty word props', () => {
    expect(node(`<w:r><w:t>if</w:t></w:r>`)).toEqual({ kind: 'run', text: 'if', style: STYLE, word: {} })
  })

  it('ignores bookmarks, proofing marks, permissions and comment ranges', () => {
    const marks = `<w:bookmarkStart w:id="0" w:name="b"/><w:proofErr w:type="spellStart"/><w:permStart w:id="1"/><w:permEnd w:id="1"/><w:commentRangeStart w:id="2"/><w:commentRangeEnd w:id="2"/><w:bookmarkEnd w:id="0"/>`
    expect(row(`${marks}${r('x')}`)).toEqual([run('x')])
  })

  it('ignores m:argPr and m:ctrlPr in an argument', () => {
    expect(node(`<m:sSup><m:e><m:argPr>${val('argSz', '-1')}</m:argPr>${r('x')}<m:ctrlPr><w:rPr><w:i/></w:rPr></m:ctrlPr></m:e><m:sup>${r('2')}</m:sup></m:sSup>`))
      .toEqual({ kind: 'sSup', base: [run('x')], sup: [run('2')] })
  })
})

describe('parse: PowerPoint and strict markup (Review Focus 4)', () => {
  it('ignores a:rPr inside m:r', () => {
    expect(row(`<m:r><a:rPr lang="en-US" i="1"/><m:t>x</m:t></m:r>`)).toEqual([run('x')])
  })

  it('parses a strict-namespace equation the same as a transitional one', () => {
    const body = (m: string, w: string) => `<m:oMath xmlns:m="${m}" xmlns:w="${w}"><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><w:r><w:t>2</w:t></w:r></m:sup></m:sSup></m:oMath>`
    expect(tree(body(M_NS[1], W_NS[1]))).toEqual(tree(body(M_NS[0], W_NS[0])))
  })

  it('recognises math by namespace, not prefix', () => {
    expect(tree(`<q:oMath xmlns:q="${M_NS[0]}"><q:r><q:t>x</q:t></q:r></q:oMath>`)).toEqual({ kind: 'oMath', equations: [[run('x')]] })
    expect(reason(`<m:oMath xmlns:m="urn:not-math"/>`)).toBe('not-math')
  })
})

describe('parse: astral text (Review Focus 5)', () => {
  it('keeps 𝑥 typed directly as one code point', () => {
    const [first] = row(r('𝑥+1')) as Array<Extract<MathNode, { kind: 'run' }>>
    expect(first.text).toBe('\u{1D465}+1')
    expect([...first.text].length).toBe(3)
  })

  it('keeps &#x1D465; as one code point', () => {
    expect(row(r('&#x1D465;'))).toEqual([run('\u{1D465}')])
  })
})

describe('parse: refusals', () => {
  it('not-math: the root is not oMath or oMathPara', () => {
    expect(reason(`<w:p/>`)).toBe('not-math')
    expect(reason(`<m:r><m:t>x</m:t></m:r>`)).toBe('not-math')
  })

  it('unknown-element: a math element outside §22.1.2', () => {
    expect(inMath(`<m:frob>${r('x')}</m:frob>`)).toBe('unknown-element')
    expect(inMath(`<m:f><m:fPr><m:frob/></m:fPr><m:num/><m:den/></m:f>`)).toBe('unknown-element')
  })

  it('unknown-element: a known math element out of place', () => {
    expect(inMath(`<m:num>${r('x')}</m:num>`)).toBe('unknown-element')
    expect(inMath(`<m:f><m:num/><m:num/><m:den/></m:f>`)).toBe('unknown-element')
  })

  it('foreign-element: an element in another namespace that is not allow-listed', () => {
    expect(inMath(`<w:hyperlink>${r('x')}</w:hyperlink>`)).toBe('foreign-element')
    expect(inMath(`<v:shape xmlns:v="urn:schemas-microsoft-com:vml"/>`)).toBe('foreign-element')
    expect(inMath(`<m:r><w:footnotePr/><m:t>x</m:t></m:r>`)).toBe('foreign-element')
  })

  it('foreign-element: non-whitespace text outside a run', () => {
    expect(inMath(`x`)).toBe('foreign-element')
    expect(row(` ${r('x')} `)).toEqual([run('x')])
  })

  it('unsupported-run-content: breaks, drawings, objects, fields and notes in a math run', () => {
    for (const name of ['br', 'cr', 'drawing', 'object', 'pict', 'fldChar', 'instrText', 'footnoteReference', 'endnoteReference']) {
      expect(inMath(`<m:r><m:t>a</m:t><w:${name}/></m:r>`), name).toBe('unsupported-run-content')
      expect(inMath(`<w:r><w:t>a</w:t><w:${name}/></w:r>`), name).toBe('unsupported-run-content')
    }
  })

  it('unsupported-run-content: a w:sym without a valid character', () => {
    expect(inMath(`<m:r><w:sym w:font="Symbol" w:char="zz"/></m:r>`)).toBe('unsupported-run-content')
  })

  it('missing-argument: a structure without a required child', () => {
    expect(inMath(`<m:f><m:num>${r('a')}</m:num></m:f>`)).toBe('missing-argument')
    expect(inMath(`<m:sSubSup><m:e/><m:sub/></m:sSubSup>`)).toBe('missing-argument')
    expect(inMath(`<m:d/>`)).toBe('missing-argument')
    expect(inMath(`<m:m/>`)).toBe('missing-argument')
    expect(inMath(`<m:m><m:mr/></m:m>`)).toBe('missing-argument')
  })

  it('symbol-font: a w:sym in the private-use symbol range', () => {
    expect(inMath(`<m:r><w:sym w:font="Symbol" w:char="F0B4"/></m:r>`)).toBe('symbol-font')
    expect(inMath(`<m:r><w:sym w:font="Symbol" w:char="F000"/></m:r>`)).toBe('symbol-font')
    expect(inMath(`<m:r><w:sym w:font="Symbol" w:char="F0FF"/></m:r>`)).toBe('symbol-font')
    expect(row(`<m:r><w:sym w:font="Symbol" w:char="F100"/></m:r>`)).toEqual([run('')])
  })

  it('passes an XML refusal through unchanged', () => {
    expect(reason(`<m:oMath>`)).toBe('xml-malformed')
    expect(reason(`<!DOCTYPE m><m:oMath/>`)).toBe('xml-doctype')
  })

  it('never throws on odd node shapes', () => {
    expect(reason({ nodeType: 1 } as never)).toBe('not-math')
    expect(reason({ nodeType: 3, nodeValue: 'x' } as never)).toBe('not-math')
    expect(() => parse({ nodeType: 1, namespaceURI: M_NS[0], localName: 'oMath', childNodes: [{ nodeType: 1, namespaceURI: M_NS[0], localName: 'r' }] } as never)).not.toThrow()
  })
})

describe('parseMathSettings', () => {
  it('undefined gives the documented defaults', () => {
    expect(parseMathSettings(undefined)).toEqual(DEFAULT_MATH_SETTINGS)
    expect(DEFAULT_MATH_SETTINGS).toEqual({
      brkBin: 'before', brkBinSub: '--', defJc: 'centerGroup', dispDef: true, interSp: 0, intraSp: 0, intLim: 'subSup', naryLim: 'undOvr',
      lMargin: 0, rMargin: 0, mathFont: 'Cambria Math', postSp: 0, preSp: 0, smallFrac: false, wrapIndent: 1440, wrapRight: false,
    })
  })

  it('each child of m:mathPr overrides its own field', () => {
    const settings = (child: string) => {
      const node = readXml(`<m:mathPr>${child}</m:mathPr>`)
      if ('refused' in node) throw new Error('read failed')
      return parseMathSettings(node)
    }
    expect(settings(val('brkBin', 'repeat')).brkBin).toBe('repeat')
    expect(settings(val('brkBinSub', '+-')).brkBinSub).toBe('+-')
    expect(settings(val('defJc', 'left')).defJc).toBe('left')
    expect(settings(val('dispDef', '0')).dispDef).toBe(false)
    expect(settings(val('interSp', '120')).interSp).toBe(120)
    expect(settings(val('intraSp', '60')).intraSp).toBe(60)
    expect(settings(val('intLim', 'undOvr')).intLim).toBe('undOvr')
    expect(settings(val('naryLim', 'subSup')).naryLim).toBe('subSup')
    expect(settings(val('lMargin', '10')).lMargin).toBe(10)
    expect(settings(val('rMargin', '20')).rMargin).toBe(20)
    expect(settings(val('mathFont', 'STIX Two Math')).mathFont).toBe('STIX Two Math')
    expect(settings(val('postSp', '30')).postSp).toBe(30)
    expect(settings(val('preSp', '40')).preSp).toBe(40)
    expect(settings(val('smallFrac')).smallFrac).toBe(true)
    expect(settings(val('wrapIndent', '720')).wrapIndent).toBe(720)
    expect(settings(val('wrapRight', '1')).wrapRight).toBe(true)
    // Other fields keep their defaults.
    expect(settings(val('wrapRight', '1'))).toEqual({ ...DEFAULT_MATH_SETTINGS, wrapRight: true })
  })

  it('an invalid value keeps the default', () => {
    const node = readXml(`<m:mathPr>${val('brkBin', 'sideways')}${val('wrapIndent', 'x')}</m:mathPr>`)
    if ('refused' in node) throw new Error('read failed')
    expect(parseMathSettings(node)).toEqual(DEFAULT_MATH_SETTINGS)
  })
})
