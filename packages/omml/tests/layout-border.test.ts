/** Border box (m:borderBox) and the `line` draw item: plan ruling 10. */
import { describe, expect, it } from 'vitest'
import { draw, type DrawItem, type MathBox } from '../src/index'
import { box, k, oMath, part, r, reason } from './helpers/layout'
import { recordingCtx } from './helpers/recording-ctx'

const border = (body: string, pr = '') => `<m:borderBox>${pr ? `<m:borderBoxPr>${pr}</m:borderBoxPr>` : ''}<m:e>${body}</m:e></m:borderBox>`
const on = (name: string) => `<m:${name} m:val="1"/>`
type Rule = Extract<DrawItem, { kind: 'rule' }>
type Line = Extract<DrawItem, { kind: 'line' }>
const rules = (b: MathBox) => b.items.filter((i): i is Rule => i.kind === 'rule')
const lines = (b: MathBox) => b.items.filter((i): i is Line => i.kind === 'line')
const t = () => k('OverbarRuleThickness')

describe('border box', () => {
  it('borderBox lays out', () => {
    expect(reason(oMath(border(r('a'))))).toBe('ok')
  })

  it('four rules frame the base with 3 × OverbarRuleThickness padding', () => {
    const b = box(border(r('x')))
    const base = part(b, '0:borderBox.base')
    const pad = 3 * t()
    expect(base.x).toBeCloseTo(t() + pad, 9)
    expect(b.width).toBeCloseTo(base.width + 2 * (t() + pad), 9)
    expect(b.ascent).toBeCloseTo(base.ascent + t() + pad, 9)
    expect(b.descent).toBeCloseTo(base.descent + t() + pad, 9)
    const top = part(b, '0:borderBox.rule.top'), bot = part(b, '0:borderBox.rule.bot')
    const left = part(b, '0:borderBox.rule.left'), right = part(b, '0:borderBox.rule.right')
    expect(top.ascent).toBeCloseTo(b.ascent, 9)
    expect(top.ascent - (-top.descent)).toBeCloseTo(t(), 9)
    expect(bot.descent).toBeCloseTo(b.descent, 9)
    expect(left.x).toBe(0)
    expect(right.x + right.width).toBeCloseTo(b.width, 9)
    expect(rules(b)).toHaveLength(4)
    for (const rule of rules(b)) expect(Math.min(rule.w, rule.h)).toBeCloseTo(t(), 9)
  })

  it('hide flags drop that side and keep the padding', () => {
    const full = box(border(r('x')))
    const b = box(border(r('x'), on('hideTop') + on('hideLeft')))
    expect(rules(b)).toHaveLength(2)
    expect([b.width, b.ascent, b.descent]).toEqual([full.width, full.ascent, full.descent])
    expect(() => part(b, '0:borderBox.rule.top')).toThrow()
  })

  it('strikes: H through the vertical middle, V through the horizontal middle, BLTR from bottom-left to top-right', () => {
    const b = box(border(r('x'), on('strikeH') + on('strikeV') + on('strikeBLTR') + on('strikeTLBR') + on('hideTop') + on('hideBot') + on('hideLeft') + on('hideRight')))
    const [h, v] = rules(b)
    const innerTop = -b.ascent + t(), innerBot = b.descent - t()
    expect(h.y + h.h / 2).toBeCloseTo((innerTop + innerBot) / 2, 9)
    expect(h.h).toBeCloseTo(t(), 9)
    expect(v.x + v.w / 2).toBeCloseTo(b.width / 2, 9)
    const [bltr, tlbr] = lines(b)
    expect([bltr.x, bltr.y, bltr.x + bltr.w, bltr.y + bltr.h].map(n => Math.round(n * 1e6) / 1e6)).toEqual([t(), innerBot, b.width - t(), innerTop].map(n => Math.round(n * 1e6) / 1e6))
    expect(tlbr.y).toBeCloseTo(innerTop, 9)
    expect(tlbr.y + tlbr.h).toBeCloseTo(innerBot, 9)
    expect(bltr.thickness).toBeCloseTo(t(), 9)
  })

  it('draw paints a line item as one filled quadrilateral', () => {
    const b = box(border(r('x'), on('strikeBLTR') + on('hideTop') + on('hideBot') + on('hideLeft') + on('hideRight')))
    const ctx = recordingCtx()
    draw(ctx, { ...b, items: lines(b) }, 10, 20)
    const [l] = lines(b)
    const names = ctx.calls.map(c => c[0])
    expect(names).toEqual(['save', 'fillStyle', 'beginPath', 'moveTo', 'lineTo', 'lineTo', 'lineTo', 'closePath', 'fill', 'restore'])
    const corners = ctx.calls.filter(c => c[0] === 'moveTo' || c[0] === 'lineTo').map(c => [c[1] as number, c[2] as number])
    const len = Math.hypot(l.w, l.h)
    const nx = (-l.h / len) * (l.thickness / 2), ny = (l.w / len) * (l.thickness / 2)
    const [x1, y1, x2, y2] = [l.x, l.y, l.x + l.w, l.y + l.h]
    const expected = [[x1 + nx, y1 + ny], [x2 + nx, y2 + ny], [x2 - nx, y2 - ny], [x1 - nx, y1 - ny]].map(([x, y]) => [x + 10, y + 20])
    corners.forEach(([x, y], i) => {
      expect(x).toBeCloseTo(expected[i][0], 9)
      expect(y).toBeCloseTo(expected[i][1], 9)
    })
  })

  it('an empty base still gets a frame', () => {
    const b = box(border(''))
    expect(rules(b)).toHaveLength(4)
    expect(b.width).toBeCloseTo(2 * 4 * t(), 9)
    expect([b.width, b.ascent, b.descent, ...b.items.flatMap(i => (i.kind === 'rule' ? [i.x, i.y, i.w, i.h] : []))].every(Number.isFinite)).toBe(true)
  })
})
