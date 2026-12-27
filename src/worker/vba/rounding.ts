import { roundAmount } from '../../core/worksheetMath'
import type { Syntax } from './syntax'
import type { RoundingKind } from './wire'

// Excel worksheet rounding uses decimal places, unlike VBA's ties-to-even
// Currency Round. Work on the shortest decimal form of the finite Double
// so multiplying by a power of ten cannot move a tie (e.g. 1.005).
export function worksheetRound(s: Syntax, t: number, mode: RoundingKind, value: number, digits: number): number {
  s.spend(t)
  if (!Number.isInteger(digits) || digits < -15 || digits > 15)
    s.fail('Unsupported', 'rounding digits', t)
  const result = roundAmount(value, digits, mode)
  if (!Number.isFinite(result)) s.fail('Runtime', 'overflow', t)
  return result
}
