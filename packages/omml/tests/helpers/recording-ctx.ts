/** A MathCanvas that records every call and assignment as a tuple. */
import type { MathCanvas } from '../../src/index'

export type Call = [string, ...unknown[]]

export function recordingCtx(): MathCanvas & { calls: Call[] } {
  const calls: Call[] = []
  const rec = (name: string) => (...args: unknown[]) => { calls.push([name, ...args]) }
  return {
    calls,
    set fillStyle(value: unknown) { calls.push(['fillStyle', value]) },
    get fillStyle() { return undefined },
    save: rec('save'), restore: rec('restore'), beginPath: rec('beginPath'), moveTo: rec('moveTo'), lineTo: rec('lineTo'),
    bezierCurveTo: rec('bezierCurveTo'), closePath: rec('closePath'), fill: rec('fill'), fillRect: rec('fillRect'),
  }
}
