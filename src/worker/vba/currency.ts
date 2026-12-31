import type { Syntax } from './syntax'

// Currency is a signed 64-bit integer counting ten-thousandths. Every function
// takes and returns that scaled integer. Operands are checked first, so no
// temporary exceeds 128 bits.
const SCALE = 10_000n
const MAX = 9_223_372_036_854_775_807n
const MIN = -MAX - 1n
// First whole amount outside the range on either side.
const LIMIT = 922_337_203_685_478
// A fraction below 2^-15 is under half a unit. Any larger one is a multiple of
// 2^-67, the last bit of a binary64 value at 2^-15.
const TINY = 2 ** -15
const FRACTION = 2 ** 67
const FRACTION_UNITS = 1n << 67n

export function checked(s: Syntax, t: number, n: bigint): bigint {
  if (n < MIN || n > MAX) s.fail('Runtime', 'overflow', t)
  return n
}

// The lexer bounds the token and validates the decimal grammar before binding.
export function currencyLiteral(s: Syntax, t: number): bigint {
  s.spend(t)
  const [whole, fraction = ''] = s.raw(t).slice(0, -1).split('.')
  const digits = (whole + fraction.padEnd(4, '0')).replace(/^0+/, '') || '0'
  if (digits.length > 19) s.fail('Runtime', 'overflow', t)
  return checked(s, t, BigInt(digits))
}

/** n / d to the nearest integer, ties to even. d is positive. */
function divide(n: bigint, d: bigint): bigint {
  const quotient = n / d, rest = n % d
  const twice = 2n * (rest < 0n ? -rest : rest)
  if (twice < d || (twice === d && quotient % 2n === 0n)) return quotient
  return quotient + (n < 0n ? -1n : 1n)
}

/** Requires |n| < LIMIT. The split and the scaling by a power of two are exact. */
function scaled(n: number): bigint {
  const whole = Math.trunc(n), fraction = n - whole
  const units = BigInt(whole) * SCALE
  if (Math.abs(fraction) < TINY) return units
  // units is even, so rounding the fraction alone keeps ties to even.
  return units + divide(BigInt(fraction * FRACTION) * SCALE, FRACTION_UNITS)
}

export function fromNumber(s: Syntax, t: number, n: number): bigint {
  // Written so that NaN fails too.
  if (!(Math.abs(n) < LIMIT)) s.fail('Runtime', 'overflow', t)
  return checked(s, t, scaled(n))
}

export function rounded(s: Syntax, t: number, n: bigint, places: number): bigint {
  if (places > 4) s.fail('Unsupported', 'Round places', t)
  if (!Number.isInteger(places) || places < 0) s.fail('Runtime', 'Round places', t)
  const step = 10n ** BigInt(4 - places)
  return checked(s, t, divide(checked(s, t, n), step) * step)
}

/**
 * The amount Excel stores when a Currency goes through Range.Value: two
 * decimals, ties away from zero (7.125 becomes 7.13 and -7.125 becomes
 * -7.13). Measured in Excel for Mac 16.118, validation V58.
 */
export function cellAmount(n: bigint): bigint {
  const whole = n / 100n, rest = n % 100n
  return (whole + (rest >= 50n ? 1n : rest <= -50n ? -1n : 0n)) * 100n
}

export function product(s: Syntax, t: number, a: bigint, b: bigint): bigint {
  return checked(s, t, divide(checked(s, t, a) * checked(s, t, b), SCALE))
}

export function toNumber(s: Syntax, t: number, n: bigint): number {
  checked(s, t, n)
  // Parse at most 20 signed digits with a fixed exponent. Converting the
  // scaled integer to Number first would lose bits above 2^53.
  const result = Number(String(n) + 'e-4')
  if (scaled(result) !== n) s.fail('Unsupported', 'numeric precision', t)
  return result
}

/**
 * A number as a 16- or 32-bit integer: the nearest whole number, ties to
 * even, then the range check, so 32767.4 fits an Integer and 32767.5 does
 * not. A bigint is a Currency amount in ten-thousandths and is rounded
 * exactly. A number must be finite.
 */
export function integerValue(s: Syntax, t: number, value: number | bigint, bits: 16 | 32): number {
  const limit = 2 ** (bits - 1)
  let whole: number
  if (typeof value === 'bigint') {
    // At most 15 digits, so the quotient is an exact Number.
    whole = Number(divide(checked(s, t, value), SCALE))
  } else {
    if (!Number.isFinite(value)) s.fail('Runtime', 'overflow', t)
    // Exact: a double of 2^52 or more is already whole.
    const floor = Math.floor(value), rest = value - floor
    whole = rest < 0.5 ? floor : rest > 0.5 || floor % 2 !== 0 ? floor + 1 : floor
  }
  if (whole < -limit || whole >= limit) s.fail('Runtime', 'overflow', t)
  // Never negative zero.
  return whole === 0 ? 0 : whole
}
