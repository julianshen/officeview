// Pure worksheet arithmetic shared by the formula evaluator and the isolated
// worker. The caller provides scratch space and handles its own error policy.
// Excel for Mac 16.118.1 cancels residuals strictly below eight
// binary64 steps at the left operand's exponent. Read the bits directly
// because log2 can round up just below a power of two. Only an ungrouped
// final + or - gets this treatment, never arithmetic inside a call.
export function finalSum(left: number, right: number, scratch: DataView): number {
  const sum = left + right
  if (!left || !right || (left < 0) === (right < 0)) return sum
  scratch.setFloat64(0, left)
  const exponent = (scratch.getUint16(0) >>> 4) & 0x7ff
  if (!exponent) return sum // no evidence for subnormal operands
  return Math.abs(sum) < 2 ** (exponent - 1023 - 52 + 3) ? 0 : sum
}

// Callers supply integral digits. Return a nonfinite value on overflow.
export function roundAmount(value: number, digits: number, mode: 'round' | 'roundup' | 'rounddown'): number {
  if (value === 0) return 0
  // Apply Excel's observed 15-digit input precision here, before deciding
  // which decimal digits to discard. 4.35 * 100 is just below 435 in binary,
  // but ROUND to tens must see the tie, and ROUNDDOWN to units keeps 435.
  value = Number(value.toPrecision(15))
  if (!Number.isFinite(value)) return value
  const [mantissa, exp = '0'] = String(Math.abs(value)).split('e')
  const [whole, fraction = ''] = mantissa.split('.')
  const discard = fraction.length - Number(exp) - digits
  if (discard <= 0) return value
  // Directional rounding away from zero can exceed the finite range.
  if (digits < -308) return mode === 'roundup' ? Infinity : 0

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
  return value < 0 ? -result : result
}

// Excel shortens the significand of a typed formula constant before
// evaluation. This is decimal truncation, distinct from ROUND's input rule.
// Call only on unsigned numeric tokens, never on cell values or VBA literals.
export function worksheetLiteral(token: string): number {
  if (token.length <= 15) return Number(token)
  let significant = 0
  for (let i = 0; i < token.length; i++) {
    const ch = token[i]
    if (ch === 'E' || ch === 'e') break
    if (ch === '.' || (significant === 0 && ch === '0')) continue
    if (++significant === 16) {
      const suffix = token.slice(i).split(/([eE])/)
      suffix[0] = suffix[0].replace(/[0-9]/g, '0')
      return Number(token.slice(0, i) + suffix.join(''))
    }
  }
  return Number(token)
}

// Relational tests and conditional aggregations compare at 15 significant
// digits. Exact lookups and the values selected by a criterion stay raw.
export function comparisonNumber(value: number): number {
  if (Number.isSafeInteger(value) && Math.abs(value) < 1e15) return value
  const rounded = Number(value.toPrecision(15))
  return Number.isFinite(rounded) ? rounded : value
}
