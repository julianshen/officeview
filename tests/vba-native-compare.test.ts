import { expect, it } from 'vitest'
import { compare } from '../scripts/vba-native-compare'

it('reports match, mismatch and viewer-regression in case order', () => {
  const result = compare(
    [{ id: 'a', expected: 1 }, { id: 'b', expected: 2 }, { id: 'c', expected: 3 }, { id: 'd', expected: 4 }],
    new Map([['a', 1], ['b', 99], ['c', 3], ['d', 44]]),
    new Map([['a', 1], ['b', 2], ['c', 33], ['d', 44]]),
  )
  expect(result).toEqual([
    { id: 'a', expected: 1, native: 1, viewer: 1, status: 'match' },
    { id: 'b', expected: 2, native: 99, viewer: 2, status: 'mismatch' },
    { id: 'c', expected: 3, native: 3, viewer: 33, status: 'viewer-regression' },
    { id: 'd', expected: 4, native: 44, viewer: 44, status: 'viewer-regression' },
  ])
})

it('uses exact equality and normalizes negative zero', () => {
  const [exact] = compare([{ id: 'a', expected: 0.3 }], new Map([['a', 0.1 + 0.2]]), new Map([['a', 0.3]]))
  expect(exact.status).toBe('mismatch')
  const [zero] = compare([{ id: 'z', expected: -0 }], new Map([['z', -0]]), new Map([['z', 0]]))
  expect(zero.status).toBe('match')
  expect(Object.is(zero.expected, 0)).toBe(true)
  expect(Object.is(zero.native, -0)).toBe(false)
  expect(Object.is(zero.viewer, -0)).toBe(false)
})

it('fails explicitly on duplicate ids', () => {
  expect(() => compare([{ id: 'a', expected: 1 }, { id: 'a', expected: 2 }], new Map(), new Map()))
    .toThrowError('duplicate case id: a')
})

it('fails explicitly on missing and extra ids', () => {
  const cases = [{ id: 'a', expected: 1 }, { id: 'b', expected: 2 }]
  expect(() => compare(cases, new Map([['a', 1]]), new Map([['a', 1], ['b', 2]])))
    .toThrowError('missing native ids: b')
  expect(() => compare(cases, new Map([['a', 1], ['b', 2]]), new Map([['a', 1]])))
    .toThrowError('missing viewer ids: b')
  expect(() => compare(cases, new Map([['a', 1], ['b', 2], ['z', 9]]), new Map([['a', 1], ['b', 2]])))
    .toThrowError('extra native ids: z')
  expect(() => compare(cases, new Map([['a', 1], ['b', 2]]), new Map([['a', 1], ['b', 2], ['y', 9]])))
    .toThrowError('extra viewer ids: y')
})

it('fails explicitly on nonfinite values', () => {
  const cases = [{ id: 'a', expected: 1 }]
  const both = new Map([['a', 1]])
  expect(() => compare([{ id: 'a', expected: Number.NaN }], both, both)).toThrowError('nonfinite expected for a')
  expect(() => compare(cases, new Map([['a', Infinity]]), both)).toThrowError('nonfinite native value for a')
  expect(() => compare(cases, both, new Map([['a', -Infinity]]))).toThrowError('nonfinite viewer value for a')
})

it('accepts empty inputs', () => {
  expect(compare([], new Map(), new Map())).toEqual([])
})
