import { describe, expect, it } from 'vitest'
import { parseXmlOrdered } from '../src/core/xml'
import { OMML_TEXT_DEPTH_LIMIT, ommlLinearText } from '../src/docx/math-text'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const r = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const linear = (body: string) => ommlLinearText(parseXmlOrdered(`<m:oMath ${NS}>${body}</m:oMath>`))

describe('ommlLinearText', () => {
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
  it('accent and bar', () => {
    expect(linear(`<m:acc><m:e>${r('x')}</m:e></m:acc>`)).toBe('x̂')
    expect(linear(`<m:bar><m:e>${r('x')}</m:e></m:bar>`)).toBe('x̅')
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
  it('unknown elements contribute their text; property elements do not', () => {
    expect(linear(`<m:foo><m:fooPr>${r('hidden')}</m:fooPr>${r('z')}</m:foo>`)).toBe('z')
  })
  it('embedded Word runs and box wrappers', () => {
    expect(linear(`<m:box><m:e><w:r><w:t>if </w:t></w:r>${r('x')}</m:e></m:box><m:borderBox><m:e>${r('y')}</m:e></m:borderBox>`)).toBe('if xy')
  })
  it('display paragraph joins equations by newline', () => {
    const para = parseXmlOrdered(`<m:oMathPara ${NS}><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>${r('a=1')}</m:oMath><m:oMath>${r('b=2')}</m:oMath></m:oMathPara>`)
    expect(ommlLinearText(para)).toBe('a=1\nb=2')
  })
  it('nesting past the text depth limit is read flat and keeps the text', () => {
    // The XML parser accepts about 100 nested tags; box/e nesting counts one text level per tag, so 40 pairs (80
    // levels) passes OMML_TEXT_DEPTH_LIMIT and reaches the flat reader.
    const depth = 40
    const xml = `<m:oMath ${NS}>${'<m:box><m:e>'.repeat(depth)}${r('x')}${r('y')}${'</m:e></m:box>'.repeat(depth)}</m:oMath>`
    const start = performance.now()
    const text = ommlLinearText(parseXmlOrdered(xml))
    expect(performance.now() - start).toBeLessThan(200)
    expect(text).toBe('xy')
    expect(2 * depth).toBeGreaterThan(OMML_TEXT_DEPTH_LIMIT)
  })
})
