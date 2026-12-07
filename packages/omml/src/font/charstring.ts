/**
 * Type 2 charstring interpreter. It emits path commands in the same order and with the same arithmetic as fontTools'
 * T2OutlineExtractor (each contour closed with Z at the next moveto and at the end), so outlines can be checked
 * against its oracle. Limits: subroutine nesting 10, argument stack 48, 65,536 operators per glyph. The deprecated
 * arithmetic and storage operators, seac (endchar with 4 arguments) and reserved operators refuse. Every drawing
 * operator takes exactly the operand counts the Type 2 specification allows, a glyph must end with endchar, and a
 * subroutine must end with return or endchar: anything else refuses rather than drawing a partial or NaN path.
 */
import type { CffFont, Index } from './cff.js'
import { FontReadError, type Reader } from './reader.js'

export type PathCommand = ['M', number, number] | ['L', number, number] | ['C', number, number, number, number, number, number] | ['Z']
export type GlyphOutline = readonly PathCommand[]

export const CHARSTRING_LIMITS = { subrDepth: 10, stack: 48, operators: 65_536 } as const

function bias(index: Index | undefined): number {
  const count = index?.count ?? 0
  return count < 1240 ? 107 : count < 33900 ? 1131 : 32768
}

class Interpreter {
  private stack: number[] = []
  private readonly path: PathCommand[] = []
  private x = 0
  private y = 0
  private sawMoveTo = false
  private gotWidth = false
  private hintCount = 0
  private hintMaskBytes = 0
  private operators = 0
  private ended = false
  private readonly localBias: number
  private readonly globalBias: number

  constructor(private readonly cff: CffFont) {
    this.localBias = bias(cff.localSubrs)
    this.globalBias = bias(cff.globalSubrs)
  }

  run(charString: Reader): PathCommand[] {
    this.execute(charString, 0)
    if (!this.ended) throw new FontReadError('charstring ends without endchar')
    this.endPath()
    return this.path
  }

  private push(value: number): void {
    if (this.stack.length >= CHARSTRING_LIMITS.stack) throw new FontReadError(`argument stack deeper than ${CHARSTRING_LIMITS.stack}`)
    this.stack.push(value)
  }

  private popall(): number[] {
    const args = this.stack
    this.stack = []
    return args
  }

  /** Pops all arguments, taking an optional leading width the first time (odd count, or even when `evenOdd`). */
  private popallWidth(evenOdd = 0): number[] {
    let args = this.popall()
    if (!this.gotWidth) {
      if (evenOdd ^ (args.length % 2)) args = args.slice(1)
      this.gotWidth = true
    }
    return args
  }

  private countHints(): void {
    this.hintCount += this.popallWidth().length >> 1
  }

  private moveTo(dx: number, dy: number): void {
    this.x += dx
    this.y += dy
    this.path.push(['M', this.x, this.y])
    this.sawMoveTo = true
  }

  private lineTo(dx: number, dy: number): void {
    if (!this.sawMoveTo) this.moveTo(0, 0)
    this.x += dx
    this.y += dy
    this.path.push(['L', this.x, this.y])
  }

  private curveTo(dxa: number, dya: number, dxb: number, dyb: number, dxc: number, dyc: number): void {
    if (!this.sawMoveTo) this.moveTo(0, 0)
    const x1 = this.x + dxa, y1 = this.y + dya
    const x2 = x1 + dxb, y2 = y1 + dyb
    this.x = x2 + dxc
    this.y = y2 + dyc
    this.path.push(['C', x1, y1, x2, y2, this.x, this.y])
  }

  private endPath(): void {
    if (this.sawMoveTo) this.path.push(['Z'])
    this.sawMoveTo = false
  }

  /** Checks an operand count: at least `min`, and `min` plus a whole number of `step`s (step 0: exactly `min`). */
  private need(args: number[], min: number, op: string, step = 0, alsoPlus = -1): void {
    const extra = args.length - min
    const fits = extra >= 0 && (step === 0 ? extra === 0 : extra % step === 0 || extra % step === alsoPlus)
    if (!fits) throw new FontReadError(`${op} with ${args.length} arguments`)
  }

  private alternatingLines(horizontal: boolean): void {
    const args = this.popall()
    this.need(args, 1, horizontal ? 'hlineto' : 'vlineto', 1)
    for (const arg of args) {
      if (horizontal) this.lineTo(arg, 0)
      else this.lineTo(0, arg)
      horizontal = !horizontal
    }
  }

  /** fontTools' vhcurveto/hvcurveto: alternate vertical-start and horizontal-start curves. */
  private alternatingCurves(vertical: boolean): void {
    let args = this.popall()
    if (args.length < 4) throw new FontReadError('alternating curve with too few arguments')
    while (args.length) {
      if (args.length < 4) throw new FontReadError('alternating curve with a partial segment')
      const [a, b, c, d] = args
      args = args.slice(4)
      const last = args.length === 1 ? args[0] : 0
      if (args.length === 1) args = []
      if (vertical) this.curveTo(0, a, b, c, d, last)
      else this.curveTo(a, 0, b, c, last, d)
      vertical = !vertical
    }
  }

  /** Runs `code`; true when it stopped at return or endchar, false when it ran off its end. */
  private execute(code: Reader, depth: number): boolean {
    if (depth > CHARSTRING_LIMITS.subrDepth) throw new FontReadError(`subroutines nested deeper than ${CHARSTRING_LIMITS.subrDepth}`)
    let i = 0
    while (i < code.length && !this.ended) {
      const b0 = code.u8(i)
      if (b0 >= 32 && b0 <= 246) { this.push(b0 - 139); i++; continue }
      if (b0 >= 247 && b0 <= 250) { this.push((b0 - 247) * 256 + code.u8(i + 1) + 108); i += 2; continue }
      if (b0 >= 251 && b0 <= 254) { this.push(-(b0 - 251) * 256 - code.u8(i + 1) - 108); i += 2; continue }
      if (b0 === 28) { this.push(code.i16(i + 1)); i += 3; continue }
      if (b0 === 255) { this.push(code.i32(i + 1) / 65536); i += 5; continue }
      if (++this.operators > CHARSTRING_LIMITS.operators) throw new FontReadError(`more than ${CHARSTRING_LIMITS.operators} operators`)
      i++
      switch (b0) {
        case 1: case 3: case 18: case 23: this.countHints(); break // hstem vstem hstemhm vstemhm
        case 19: case 20: { // hintmask cntrmask
          if (!this.hintMaskBytes) {
            this.countHints()
            this.hintMaskBytes = (this.hintCount + 7) >> 3
          }
          code.u8(i + this.hintMaskBytes - 1)
          i += this.hintMaskBytes
          break
        }
        case 21: { this.endPath(); const a = this.popallWidth(); this.need(a, 2, 'rmoveto'); this.moveTo(a[0], a[1]); break }
        case 22: { this.endPath(); const a = this.popallWidth(1); this.need(a, 1, 'hmoveto'); this.moveTo(a[0], 0); break }
        case 4: { this.endPath(); const a = this.popallWidth(1); this.need(a, 1, 'vmoveto'); this.moveTo(0, a[0]); break }
        case 5: { const a = this.popall(); this.need(a, 2, 'rlineto', 2); for (let k = 0; k + 1 < a.length; k += 2) this.lineTo(a[k], a[k + 1]); break }
        case 6: this.alternatingLines(true); break
        case 7: this.alternatingLines(false); break
        case 8: { const a = this.popall(); this.need(a, 6, 'rrcurveto', 6); for (let k = 0; k + 5 < a.length; k += 6) this.curveTo(a[k], a[k + 1], a[k + 2], a[k + 3], a[k + 4], a[k + 5]); break }
        case 24: { // rcurveline
          const a = this.popall()
          this.need(a, 8, 'rcurveline', 6)
          for (let k = 0; k < a.length - 2; k += 6) this.curveTo(a[k], a[k + 1], a[k + 2], a[k + 3], a[k + 4], a[k + 5])
          this.lineTo(a[a.length - 2], a[a.length - 1])
          break
        }
        case 25: { // rlinecurve
          const a = this.popall()
          this.need(a, 8, 'rlinecurve', 2)
          const lines = a.length - 6
          for (let k = 0; k < lines; k += 2) this.lineTo(a[k], a[k + 1])
          this.curveTo(a[lines], a[lines + 1], a[lines + 2], a[lines + 3], a[lines + 4], a[lines + 5])
          break
        }
        case 26: { // vvcurveto
          let a = this.popall()
          this.need(a, 4, 'vvcurveto', 4, 1)
          let dx1 = 0
          if (a.length % 2) { dx1 = a[0]; a = a.slice(1) }
          for (let k = 0; k + 3 < a.length; k += 4) { this.curveTo(dx1, a[k], a[k + 1], a[k + 2], 0, a[k + 3]); dx1 = 0 }
          break
        }
        case 27: { // hhcurveto
          let a = this.popall()
          this.need(a, 4, 'hhcurveto', 4, 1)
          let dy1 = 0
          if (a.length % 2) { dy1 = a[0]; a = a.slice(1) }
          for (let k = 0; k + 3 < a.length; k += 4) { this.curveTo(a[k], dy1, a[k + 1], a[k + 2], a[k + 3], 0); dy1 = 0 }
          break
        }
        case 30: this.alternatingCurves(true); break
        case 31: this.alternatingCurves(false); break
        case 10: case 29: { // callsubr callgsubr
          const local = b0 === 10
          const subrs = local ? this.cff.localSubrs : this.cff.globalSubrs
          if (!subrs) throw new FontReadError('callsubr without local subroutines')
          const n = this.stack.pop()
          if (n === undefined) throw new FontReadError('callsubr with an empty stack')
          if (!this.execute(subrs.element(n + (local ? this.localBias : this.globalBias)), depth + 1)) throw new FontReadError('subroutine ends without return or endchar')
          break
        }
        case 11: return true // return
        case 14: { // endchar
          this.endPath()
          const a = this.popallWidth()
          if (a.length) throw new FontReadError(`endchar with ${a.length} arguments (seac)`)
          this.ended = true
          return true
        }
        case 12: {
          const b1 = code.u8(i)
          i++
          this.flex(b1)
          break
        }
        default: throw new FontReadError(`reserved charstring operator ${b0}`)
      }
    }
    return this.ended
  }

  private flex(op: number): void {
    const a = this.popall()
    switch (op) {
      case 35: { // flex
        this.need(a, 13, 'flex')
        this.curveTo(a[0], a[1], a[2], a[3], a[4], a[5])
        this.curveTo(a[6], a[7], a[8], a[9], a[10], a[11])
        return
      }
      case 34: { // hflex
        this.need(a, 7, 'hflex')
        const [dx1, dx2, dy2, dx3, dx4, dx5, dx6] = a
        this.curveTo(dx1, 0, dx2, dy2, dx3, 0)
        this.curveTo(dx4, 0, dx5, -dy2, dx6, 0)
        return
      }
      case 36: { // hflex1
        this.need(a, 9, 'hflex1')
        const [dx1, dy1, dx2, dy2, dx3, dx4, dx5, dy5, dx6] = a
        this.curveTo(dx1, dy1, dx2, dy2, dx3, 0)
        this.curveTo(dx4, 0, dx5, dy5, dx6, -(dy1 + dy2 + 0 + 0 + dy5))
        return
      }
      case 37: { // flex1
        this.need(a, 11, 'flex1')
        const [dx1, dy1, dx2, dy2, dx3, dy3, dx4, dy4, dx5, dy5, d6] = a
        const dx = dx1 + dx2 + dx3 + dx4 + dx5
        const dy = dy1 + dy2 + dy3 + dy4 + dy5
        const [dx6, dy6] = Math.abs(dx) > Math.abs(dy) ? [d6, -dy] : [-dx, d6]
        this.curveTo(dx1, dy1, dx2, dy2, dx3, dy3)
        this.curveTo(dx4, dy4, dx5, dy5, dx6, dy6)
        return
      }
      default: throw new FontReadError(`charstring operator 12 ${op} (deprecated or reserved)`)
    }
  }
}

export function drawGlyph(cff: CffFont, glyphId: number): PathCommand[] {
  return new Interpreter(cff).run(cff.charStrings.element(glyphId))
}
