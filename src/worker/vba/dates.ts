import type { Syntax } from './syntax'

// Bounded proleptic Gregorian whole-day OLE Automation serial dates.
// Serial 0 is 1899-12-30; valid whole days span 0100-01-01 (-657434) through
// 9999-12-31 (2958465). No JS Date, clock, locale or Intl APIs are used.
const MIN_YEAR = 100
const MAX_YEAR = 9999
const MIN_INT16 = -32768
const MAX_INT16 = 32767
const EPOCH_DAYS = 693899 // civil days before 1899-12-30 in Hinnant's 0000-03-01 epoch
const MIN_SERIAL = -657434 // 0100-01-01
const MAX_SERIAL = 2958465 // 9999-12-31
const MAX_DAY_DELTA = MAX_SERIAL - MIN_SERIAL // 3615899
const MAX_MONTH_DELTA = (MAX_YEAR - MIN_YEAR) * 12 + 11 // 118799
const MAX_QUARTER_DELTA = Math.floor(MAX_MONTH_DELTA / 3) // 39599
const MAX_YEAR_DELTA = MAX_YEAR - MIN_YEAR // 9899

type Interval = 'd' | 'm' | 'q' | 'yyyy'

function asciiLower(text: string): string {
  let out = ''
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i)
    out += code >= 65 && code <= 90 ? String.fromCharCode(code + 32) : text[i]
  }
  return out
}

function parseInterval(s: Syntax, t: number, interval: string): Interval {
  if (interval.length === 1 || interval.length === 4) {
    switch (asciiLower(interval)) {
      case 'd':
      case 'y':
        return 'd'
      case 'm':
        return 'm'
      case 'q':
        return 'q'
      case 'yyyy':
        return 'yyyy'
    }
  }
  s.fail('Unsupported', 'date interval', t)
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0
}

function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeapYear(year) ? 29 : 28
  return month === 4 || month === 6 || month === 9 || month === 11 ? 30 : 31
}

// Howard Hinnant's proleptic Gregorian civil-to-days conversion shifted to 1899-12-30.
function civilToSerial(year: number, month: number, day: number): number {
  const yr = month <= 2 ? year - 1 : year
  const era = Math.floor(yr / 400)
  const yoe = yr - era * 400
  const doy = Math.floor((153 * (month + (month > 2 ? -3 : 9)) + 2) / 5) + day - 1
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy
  return era * 146097 + doe - EPOCH_DAYS
}

function civilFromSerial(serial: number): [year: number, month: number, day: number] {
  const z = serial + EPOCH_DAYS
  const era = Math.floor(z / 146097)
  const doe = z - era * 146097
  const yoe = Math.floor((doe - Math.floor(doe / 1460) + Math.floor(doe / 36524) - Math.floor(doe / 146096)) / 365)
  const y0 = yoe + era * 400
  const doy = doe - (365 * yoe + Math.floor(yoe / 4) - Math.floor(yoe / 100))
  const mp = Math.floor((5 * doy + 2) / 153)
  const day = doy - Math.floor((153 * mp + 2) / 5) + 1
  const month = mp + (mp < 10 ? 3 : -9)
  const year = y0 + (month <= 2 ? 1 : 0)
  return [year, month, day]
}

function checkedInt(s: Syntax, t: number, n: number): number {
  if (!Number.isFinite(n)) s.fail('Runtime', 'date range', t)
  if (!Number.isInteger(n)) s.fail('Unsupported', 'date precision', t)
  return n || 0
}

export function checkedDate(s: Syntax, t: number, serial: number): number {
  s.spend(t)
  if (!Number.isFinite(serial)) s.fail('Runtime', 'date range', t)
  const whole = Math.trunc(serial)
  if (whole < MIN_SERIAL || whole > MAX_SERIAL) s.fail('Runtime', 'date range', t)
  if (serial !== whole) s.fail('Unsupported', 'date precision', t)
  return whole || 0
}

export function dateSerial(s: Syntax, t: number, year: number, month: number, day: number): number {
  s.spend(t)
  const y = checkedInt(s, t, year)
  const m = checkedInt(s, t, month)
  const d = checkedInt(s, t, day)
  if (y >= 0 && y < MIN_YEAR) s.fail('Unsupported', 'date year', t)
  if (y < MIN_YEAR || y > MAX_YEAR || m < MIN_INT16 || m > MAX_INT16 || d < MIN_INT16 || d > MAX_INT16) {
    s.fail('Runtime', 'date range', t)
  }
  const totalMonths = y * 12 + (m - 1)
  const rolledYear = Math.floor(totalMonths / 12)
  const rolledMonth = totalMonths - rolledYear * 12 + 1
  return checkedDate(s, t, civilToSerial(rolledYear, rolledMonth, 1) + (d - 1))
}

export function datePart(s: Syntax, t: number, part: string, serial: number): number {
  s.spend(t)
  const key = part.length <= 7 ? asciiLower(part) : ''
  if (key !== 'year' && key !== 'month' && key !== 'day' && key !== 'weekday') {
    s.fail('Unsupported', 'date interval', t)
  }
  const whole = checkedDate(s, t, serial)
  if (key === 'weekday') return (((whole - 1) % 7) + 7) % 7 + 1
  const [year, month, day] = civilFromSerial(whole)
  if (key === 'year') return year
  if (key === 'month') return month
  return day
}

export function dateAdd(s: Syntax, t: number, interval: string, amount: number, serial: number): number {
  s.spend(t)
  const kind = parseInterval(s, t, interval)
  const whole = checkedDate(s, t, serial)
  const delta = checkedInt(s, t, amount)
  if (kind === 'd') {
    if (delta < -MAX_DAY_DELTA || delta > MAX_DAY_DELTA) s.fail('Runtime', 'date range', t)
    return checkedDate(s, t, whole + delta)
  }
  let deltaMonths: number
  if (kind === 'm') {
    if (delta < -MAX_MONTH_DELTA || delta > MAX_MONTH_DELTA) s.fail('Runtime', 'date range', t)
    deltaMonths = delta
  } else if (kind === 'q') {
    if (delta < -MAX_QUARTER_DELTA || delta > MAX_QUARTER_DELTA) s.fail('Runtime', 'date range', t)
    deltaMonths = delta * 3
  } else {
    if (delta < -MAX_YEAR_DELTA || delta > MAX_YEAR_DELTA) s.fail('Runtime', 'date range', t)
    deltaMonths = delta * 12
  }
  const [year, month, day] = civilFromSerial(whole)
  const totalMonths = year * 12 + (month - 1) + deltaMonths
  const targetYear = Math.floor(totalMonths / 12)
  const targetMonth = totalMonths - targetYear * 12 + 1
  if (targetYear < MIN_YEAR || targetYear > MAX_YEAR) s.fail('Runtime', 'date range', t)
  const targetDay = Math.min(day, daysInMonth(targetYear, targetMonth))
  return checkedDate(s, t, civilToSerial(targetYear, targetMonth, targetDay))
}

export function dateDiff(s: Syntax, t: number, interval: string, start: number, end: number): number {
  s.spend(t)
  const kind = parseInterval(s, t, interval)
  const startSerial = checkedDate(s, t, start)
  const endSerial = checkedDate(s, t, end)
  if (kind === 'd') return endSerial - startSerial
  const [startYear, startMonth] = civilFromSerial(startSerial)
  const [endYear, endMonth] = civilFromSerial(endSerial)
  if (kind === 'yyyy') return endYear - startYear
  if (kind === 'm') return (endYear - startYear) * 12 + (endMonth - startMonth)
  return (endYear - startYear) * 4 + (Math.floor((endMonth - 1) / 3) - Math.floor((startMonth - 1) / 3))
}
