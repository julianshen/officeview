import type { Syntax } from './syntax'
import type { RoundingKind } from './wire'

// Excel worksheet rounding uses decimal places, unlike VBA's ties-to-even
// Currency Round. Work on the shortest decimal form of the finite Double
// so multiplying by a power of ten cannot move a tie (e.g. 1.005).
export function worksheetRound(s: Syntax, t: number, mode: RoundingKind, value: number, digits: number): number {
  s.spend(t)
  if (!Number.isInteger(digits) || digits < -15 || digits > 15)
    s.fail('Unsupported', 'rounding digits', t)
  if (!Number.isFinite(value)) s.fail('Runtime', 'overflow', t)
  if (value === 0) return 0
  // Apply Excel's observed 15-digit input precision here, before deciding
  // which decimal digits to discard. 4.35 * 100 is just below 435 in binary,
  // but ROUND to tens must see the tie, and ROUNDDOWN to units keeps 435.
  value = Number(value.toPrecision(15))
  if (!Number.isFinite(value)) s.fail('Runtime', 'overflow', t)
  const [mantissa, exp = '0'] = String(Math.abs(value)).split('e')
  const [whole, fraction = ''] = mantissa.split('.')
  const discard = fraction.length - Number(exp) - digits
  if (discard <= 0) return value

  // The input has been rounded to 15 significant digits. Tiny inputs can discard hundreds of
  // places, but never construct a power or padded string of that size.
  const coefficient = (whole + fraction).replace(/^0+/, '')
  const keep = coefficient.length - discard
  let units = keep > 0 ? BigInt(coefficient.slice(0, keep)) : 0n
  const increment = mode === 'roundup'
    ? /[1-9]/.test(coefficient.slice(Math.max(0, keep)))
    : mode === 'round' && keep >= 0 && coefficient[keep] >= '5'
  if (increment) units++
  if (units === 0n) return 0
  const result = Number(String(units) + 'e' + String(-digits))
  if (!Number.isFinite(result)) s.fail('Runtime', 'overflow', t)
  return value < 0 ? -result : result
}
