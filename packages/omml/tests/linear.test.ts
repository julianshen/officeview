/**
 * Parity with stage 0 (officeview's src/docx/math-text.ts): every vector from tests/docx-omml-linear-text.test.ts and
 * the linear-text vectors of tests/docx-omml-review-fixes.test.ts whose input the package accepts, with stage 0's
 * exact output. Vectors the package refuses are listed by name with their refusal; officeview keeps stage 0's text
 * for a refused equation (stage 4), so search text does not regress.
 */
import { describe, expect, it } from 'vitest'
import { parse, toLinearText } from '../src/index'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const r = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`

function text(xml: string): string {
  const tree = parse(xml)
  if ('refused' in tree) throw new Error(`refused: ${tree.reason} ${tree.detail}`)
  return toLinearText(tree)
}

const linear = (body: string) => text(`<m:oMath ${NS}>${body}</m:oMath>`)

function refusal(body: string): string {
  const tree = parse(`<m:oMath ${NS}>${body}</m:oMath>`)
  return 'refused' in tree ? tree.reason : 'accepted'
}

describe('toLinearText: stage 0 parity (tests/docx-omml-linear-text.test.ts)', () => {
  it('superscript', () => {
    expect(linear(`${r('E')}${r('=')}${r('m')}<m:sSup><m:e>${r('c')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>`)).toBe('E=mc^2')
  })
  it('fraction wraps a multi-character numerator only', () => {
    expect(linear(`<m:f><m:num>${r('a')}${r('+')}${r('b')}</m:num><m:den>${r('c')}</m:den></m:f>`)).toBe('(a+b)/c')
  })
  it('no-bar fraction', () => {
    expect(linear(`<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${r('n')}</m:num><m:den>${r('k')}</m:den></m:f>`)).toBe('n¦k')
  })
  it('sub-superscript', () => {
    expect(linear(`<m:sSubSup><m:e>${r('x')}</m:e><m:sub>${r('i')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>`)).toBe('x_i^2')
  })
  it('radical with degree', () => {
    expect(linear(`<m:rad><m:deg>${r('3')}</m:deg><m:e>${r('x')}</m:e></m:rad>`)).toBe('√(3&x)')
  })
  it('radical without degree', () => {
    expect(linear(`<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${r('x')}${r('+1')}</m:e></m:rad>`)).toBe('√(x+1)')
  })
  it('delimiter with custom characters and separator', () => {
    expect(linear(`<m:d><m:dPr><m:begChr m:val="["/><m:sepChr m:val=","/><m:endChr m:val="]"/></m:dPr><m:e>${r('a')}</m:e><m:e>${r('b')}</m:e></m:d>`)).toBe('[a,b]')
  })
  it('delimiter defaults', () => {
    expect(linear(`<m:d><m:e>${r('a')}</m:e></m:d>`)).toBe('(a)')
  })
  it('n-ary sum with limits', () => {
    expect(linear(`<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>${r('i=1')}</m:sub><m:sup>${r('n')}</m:sup><m:e>${r('i')}</m:e></m:nary>`)).toBe('∑_(i=1)^n i')
  })
  it('n-ary default is an integral and empty limits are omitted', () => {
    expect(linear(`<m:nary><m:sub/><m:sup/><m:e>${r('f')}</m:e></m:nary>`)).toBe('∫ f')
  })
  it('function', () => {
    expect(linear(`<m:func><m:fName>${r('sin')}</m:fName><m:e>${r('x')}</m:e></m:func>`)).toBe('sin x')
  })
  it('accent and bar; a bar without pos is at the bottom (§22.1.2.84), unlike stage 0', () => {
    expect(linear(`<m:acc><m:e>${r('x')}</m:e></m:acc>`)).toBe('x̂')
    expect(linear(`<m:bar><m:e>${r('x')}</m:e></m:bar>`)).toBe('x̲')
    expect(linear(`<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${r('x')}</m:e></m:bar>`)).toBe('x̅')
    expect(linear(`<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${r('x')}</m:e></m:bar>`)).toBe('x̲')
  })
  it('group character and limits', () => {
    expect(linear(`<m:groupChr><m:e>${r('a+b')}</m:e></m:groupChr>`)).toBe('⏟(a+b)')
    expect(linear(`<m:limLow><m:e>${r('lim')}</m:e><m:lim>${r('n→∞')}</m:lim></m:limLow>`)).toBe('lim┬(n→∞)')
    expect(linear(`<m:limUpp><m:e>${r('x')}</m:e><m:lim>${r('k')}</m:lim></m:limUpp>`)).toBe('x┴k')
  })
  it('matrix', () => {
    expect(linear(`<m:m><m:mr><m:e>${r('1')}</m:e><m:e>${r('0')}</m:e></m:mr><m:mr><m:e>${r('0')}</m:e><m:e>${r('1')}</m:e></m:mr></m:m>`)).toBe('■(1&0@0&1)')
  })
  it('equation array', () => {
    expect(linear(`<m:eqArr><m:e>${r('a')}</m:e><m:e>${r('b')}</m:e></m:eqArr>`)).toBe('█(a@b)')
  })
  it('pre-scripts', () => {
    expect(linear(`<m:sPre><m:sub>${r('1')}</m:sub><m:sup>${r('2')}</m:sup><m:e>${r('X')}</m:e></m:sPre>`)).toBe('_1^2X')
  })
  it('empty equation', () => {
    expect(linear('')).toBe('')
  })
  it('hidden phantom contributes nothing; shown phantom contributes its text', () => {
    expect(linear(`${r('a')}<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>${r('b')}</m:e></m:phant>`)).toBe('a')
    expect(linear(`${r('a')}<m:phant><m:e>${r('b')}</m:e></m:phant>`)).toBe('ab')
  })
  it('does not carry over "unknown elements contribute their text": the package refuses with unknown-element', () => {
    expect(refusal(`<m:foo><m:fooPr>${r('hidden')}</m:fooPr>${r('z')}</m:foo>`)).toBe('unknown-element')
  })
  it('embedded Word runs and box wrappers', () => {
    expect(linear(`<m:box><m:e><w:r><w:t>if </w:t></w:r>${r('x')}</m:e></m:box><m:borderBox><m:e>${r('y')}</m:e></m:borderBox>`)).toBe('if xy')
  })
  it('display paragraph joins equations by newline', () => {
    expect(text(`<m:oMathPara ${NS}><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>${r('a=1')}</m:oMath><m:oMath>${r('b=2')}</m:oMath></m:oMathPara>`)).toBe('a=1\nb=2')
  })
  it('40 nested box/e pairs are within mathDepth and keep their text', () => {
    expect(linear(`${'<m:box><m:e>'.repeat(40)}${r('x')}${r('y')}${'</m:e></m:box>'.repeat(40)}`)).toBe('xy')
  })
  it('does not carry over nesting past mathDepth: 65 nested boxes refuse with math-depth', () => {
    expect(refusal(`${'<m:box><m:e>'.repeat(65)}${r('x')}${'</m:e></m:box>'.repeat(65)}`)).toBe('math-depth')
  })
})

describe('toLinearText: stage 0 parity (tests/docx-omml-review-fixes.test.ts)', () => {
  it('an equation that is only a symbol', () => {
    expect(linear(`<m:r><w:sym w:font="Symbol" w:char="00D7"/></m:r>`)).toBe('×')
  })
  it('symbols and non-breaking hyphens inside a math run', () => {
    expect(linear(`<m:r><m:t>a</m:t><w:noBreakHyphen/><w:sym w:font="Symbol" w:char="00D7"/><m:t>b</m:t></m:r>`)).toBe('a‑×b')
  })
  it('does not carry over breaks inside a math run: w:br refuses with unsupported-run-content', () => {
    expect(refusal(`<m:r><m:t>a</m:t><w:br/><m:t>b</m:t></m:r>`)).toBe('unsupported-run-content')
  })
  it('does not carry over direct m:t under an unknown element: unknown-element', () => {
    expect(refusal(`<m:foo><m:t>z</m:t></m:foo>`)).toBe('unknown-element')
  })
  it('tracked deletions and moves inside an equation stay hidden', () => {
    expect(linear(`${r('a')}<w:del><m:r><m:t>deleted</m:t></m:r></w:del><w:moveFrom><m:r><m:t>moved</m:t></m:r></w:moveFrom>${r('b')}`)).toBe('ab')
  })
  it('a hidden phantom and a deletion stay hidden under 40 nested boxes', () => {
    const hidden = `<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>${r('p')}</m:e></m:phant>`
    expect(linear(`${'<m:box><m:e>'.repeat(40)}${r('x')}${hidden}${'</m:e></m:box>'.repeat(40)}`)).toBe('x')
    const deleted = `<w:del><m:r><m:t>d</m:t></m:r></w:del>`
    expect(linear(`${'<m:box><m:e>'.repeat(40)}${r('x')}${deleted}${'</m:e></m:box>'.repeat(40)}`)).toBe('x')
  })
})

describe('toLinearText: constructs stage 0 did not cover', () => {
  it('box and borderBox give their content', () => {
    expect(linear(`<m:box><m:e>${r('a')}${r('b')}</m:e></m:box>`)).toBe('ab')
    expect(linear(`<m:borderBox><m:borderBoxPr><m:strikeH/></m:borderBoxPr><m:e>${r('c')}</m:e></m:borderBox>`)).toBe('c')
  })
  it('a hidden phant gives nothing', () => {
    expect(linear(`<m:phant><m:phantPr><m:show m:val="off"/></m:phantPr><m:e>${r('x')}</m:e></m:phant>`)).toBe('')
  })
  it('sSubSup with alnScr is the same as without', () => {
    expect(linear(`<m:sSubSup><m:sSubSupPr><m:alnScr/></m:sSubSupPr><m:e>${r('x')}</m:e><m:sub>${r('i')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>`)).toBe('x_i^2')
  })
  it('an oMathPara with m:jc joins its equations by newline', () => {
    expect(text(`<m:oMathPara ${NS}><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${r('x')}</m:oMath><m:oMath>${r('y')}</m:oMath><m:oMath>${r('z')}</m:oMath></m:oMathPara>`)).toBe('x\ny\nz')
  })
  it('an astral argument of one code point is not wrapped', () => {
    expect(linear(`<m:sSup><m:e>${r('𝑥')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>`)).toBe('𝑥^2')
  })
  it('a tab in a run is kept', () => {
    expect(linear(`<m:r><m:t>a</m:t><w:tab/><m:t>b</m:t></m:r>`)).toBe('a\tb')
  })
})
