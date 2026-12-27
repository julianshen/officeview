// recognizesCurrency is a conservative recognizer for saved XLSX currency
// formats — these cases pin its intended boundaries, not native parity.
import { describe, expect, it } from 'vitest'
import { recognizesCurrency } from '../src/xlsx/vba/currencyFormat'

const CUSTOM = 164

describe('built-in ids without a format code', () => {
  it.each([5, 6, 7, 8, 42, 44])('recognizes built-in accounting id %s', id => {
    expect(recognizesCurrency(id)).toBe(true)
  })

  it.each([0, 1, 2, 3, 4, 9, 10, 11, 12, 13, 37, 38, 39, 40, 41, 43, 49, 164, -1, 5.5, NaN])(
    'does not recognize non-currency id %s', id => {
      expect(recognizesCurrency(id)).toBe(false)
    })

  it.each([14, 15, 22, 27, 36, 45, 46, 47, 50, 58])('does not recognize date/time id %s', id => {
    expect(recognizesCurrency(id)).toBe(false)
  })
})

describe('an authored format code decides over the id', () => {
  it('rejects a plain code under a currency id', () => {
    expect(recognizesCurrency(5, '0.00')).toBe(false)
    expect(recognizesCurrency(5, '')).toBe(false)
  })

  it('accepts a currency code under a plain id', () => {
    expect(recognizesCurrency(0, '$#,##0.00')).toBe(true)
    expect(recognizesCurrency(164, '$#,##0.00_);($#,##0.00)')).toBe(true)
  })
})

describe('bare currency symbols', () => {
  it.each([
    '$#,##0.00',
    '#,##0.00 €',
    '£#,##0',
    '¥#,##0',
    '￥#,##0',
    '$* #,##0.00',
    '_($* #,##0_);_($* (#,##0)',
  ])('recognizes %s', code => {
    expect(recognizesCurrency(CUSTOM, code)).toBe(true)
  })

  it.each([
    '#,##0.00',
    '#,##0_);(#,##0)',
    '_(* #,##0_);_(* (#,##0)',
    '0.00%',
    '# ?/?',
  ])('does not recognize symbol-less %s', code => {
    expect(recognizesCurrency(CUSTOM, code)).toBe(false)
  })
})

describe('bracketed currency tags', () => {
  it.each([
    '[$$-409]#,##0',
    '[$€-407]#,##0.00',
    '[$£-809]#,##0',
    '[$¥-411]#,##0',
    '[Red]$#,##0',
    '[>100]$#,##0;[Red]#,##0',
  ])('recognizes %s', code => {
    expect(recognizesCurrency(CUSTOM, code)).toBe(true)
  })

  it.each([
    '[$-409]#,##0',
    '[$-en-US]#,##0.00',
    '[$USD-409]#,##0',
    '[Red]#,##0',
    '[h]:mm:ss',
  ])('does not recognize locale-only or non-currency tag in %s', code => {
    expect(recognizesCurrency(CUSTOM, code)).toBe(false)
  })
})

describe('quoted and escaped symbols are literals, not currency tokens', () => {
  it.each([
    '"$"#,##0',
    '#,##0" €"',
    '"USD" #,##0',
    '\\$#,##0',
    '\\€#,##0',
    '"a""$"0',
    '"$;x"0;0',
  ])('does not recognize %s', code => {
    expect(recognizesCurrency(CUSTOM, code)).toBe(false)
  })

  it('still recognizes a bare symbol after a quoted literal', () => {
    expect(recognizesCurrency(CUSTOM, '"USD: "$#,##0')).toBe(true)
  })
})

describe('sections', () => {
  it.each([
    '$#,##0;-$#,##0',
    '#,##0;-$#,##0',
    '0.00;;$0',
    '0.00;$0',
  ])('recognizes a symbol in the positive/negative/zero sections of %s', code => {
    expect(recognizesCurrency(CUSTOM, code)).toBe(true)
  })

  it('ignores a symbol that appears only in the text section', () => {
    expect(recognizesCurrency(CUSTOM, '0.00;;;$@')).toBe(false)
  })
})

describe('dates and General are not currency', () => {
  it.each([
    'General',
    'yyyy-mm-dd',
    'm/d/yyyy h:mm:ss',
    '[h]:mm:ss',
    'mm:ss.0',
    '"Date: "yyyy-mm-dd',
  ])('does not recognize %s', code => {
    expect(recognizesCurrency(CUSTOM, code)).toBe(false)
  })
})

describe('malformed codes fail closed', () => {
  it('does not recognize an unterminated quote or bracket', () => {
    expect(recognizesCurrency(CUSTOM, '"$#,##0')).toBe(false)
    expect(recognizesCurrency(CUSTOM, '#,##0[$$-409')).toBe(false)
  })

  it('recognizes a bare symbol before a malformed bracket', () => {
    expect(recognizesCurrency(CUSTOM, '$#,##0[')).toBe(true)
  })
})
