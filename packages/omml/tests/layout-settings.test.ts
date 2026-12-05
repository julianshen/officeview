/** Stage 3 options: unitsPerPoint, width, full settings validation, jc resolution and line placement. */
import { describe, expect, it } from 'vitest'
import { DEFAULT_MATH_SETTINGS, type MathSettings } from '../src/index'
import { lay, NS, oMath, r, reason } from './helpers/layout'

const para = (...eqs: string[]) => `<m:oMathPara ${NS}>${eqs.map(e => `<m:oMath>${e}</m:oMath>`).join('')}</m:oMathPara>`
const paraJc = (jc: string, ...eqs: string[]) =>
  `<m:oMathPara ${NS}><m:oMathParaPr><m:jc m:val="${jc}"/></m:oMathParaPr>${eqs.map(e => `<m:oMath>${e}</m:oMath>`).join('')}</m:oMathPara>`
const settings = (over: Partial<Record<keyof MathSettings, unknown>>) => ({ ...DEFAULT_MATH_SETTINGS, ...over }) as MathSettings

describe('stage 3 options', () => {
  it('unitsPerPoint and width must be finite and positive', () => {
    for (const bad of [0, -1, Number.NaN, Number.POSITIVE_INFINITY]) {
      expect(reason(oMath(r('a')), { unitsPerPoint: bad })).toBe('invalid-option')
      expect(reason(oMath(r('a')), { width: bad })).toBe('invalid-option')
    }
    expect(reason(oMath(r('a')), { unitsPerPoint: 4 / 3, width: 500 })).toBe('ok')
  })

  it('every settings field is checked against its domain', () => {
    expect(reason(oMath(r('a')), { settings: settings({ brkBin: 'sideways' }) })).toBe('invalid-option')
    expect(reason(oMath(r('a')), { settings: settings({ wrapIndent: Number.NaN }) })).toBe('invalid-option')
    expect(reason(oMath(r('a')), { settings: settings({ dispDef: 'yes' }) })).toBe('invalid-option')
    expect(reason(oMath(r('a')), { settings: settings({ defJc: 'middle' }) })).toBe('invalid-option')
    expect(reason(oMath(r('a')), { settings: settings({ mathFont: 7 }) })).toBe('invalid-option')
    expect(reason(oMath(r('a')), { settings: settings({ brkBinSub: '-+', wrapRight: true }) })).toBe('ok')
  })

  it('jc: the tree jc wins; absent jc takes defJc when dispDef is on, and stays undefined when it is off', () => {
    expect(lay(paraJc('left', r('a')), { settings: settings({ defJc: 'right' }) }).jc).toBe('left')
    expect(lay(para(r('a'))).jc).toBe('centerGroup')
    expect(lay(para(r('a')), { settings: settings({ defJc: 'right' }) }).jc).toBe('right')
    expect(lay(para(r('a')), { settings: settings({ dispDef: false }) }).jc).toBeUndefined()
  })

  it('lines carry their equation index', () => {
    expect(lay(para(r('a'), r('b'), r('c'))).lines.map(l => l.equation)).toEqual([0, 1, 2])
    expect(lay(oMath(r('a'))).lines[0].equation).toBe(0)
  })

  it('with a width, an unbroken display line is placed by jc between the margins', () => {
    const margins = { lMargin: 1440, rMargin: 1440 }
    // Wide enough that nothing breaks (Task 8): placement by jc applies to unbroken lines.
    const at = (jc: string, ...eqs: string[]) => lay(paraJc(jc, ...eqs), { width: 10000, settings: settings(margins) }).lines
    const [left] = at('left', r('a'))
    expect(left.x).toBeCloseTo(72, 9)
    const [right] = at('right', r('a'))
    expect(right.x! + right.width).toBeCloseTo(10000 - 72, 9)
    const [center] = at('center', r('a'))
    expect(center.x! + center.width / 2).toBeCloseTo(5000, 9)
    const group = at('centerGroup', r('a'), r('a+b+c'))
    expect(group[0].x).toBeCloseTo(group[1].x!, 9)
    expect(group[1].x! + group[1].width / 2).toBeCloseTo(5000, 9)
    const centered = at('center', r('a'), r('a+b+c'))
    expect(centered[0].x).not.toBeCloseTo(centered[1].x!, 3)
  })

  it('unitsPerPoint scales twips: 1440 twips at 2 units per point is 144', () => {
    const [line] = lay(paraJc('left', r('a')), { width: 1000, unitsPerPoint: 2, settings: settings({ lMargin: 1440 }) }).lines
    expect(line.x).toBeCloseTo(144, 9)
  })

  it('without a width, x is absent', () => {
    expect(lay(para(r('a'))).lines[0].x).toBeUndefined()
  })
})
