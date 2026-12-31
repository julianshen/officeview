import { describe, expect, it } from 'vitest'
import { axisBands } from '../src/components/xlsx/remotePrint'

/** An axis of the given sizes. */
function axis(sizes: number[]) {
  const starts: number[] = []
  let at = 0
  for (const size of sizes) { starts.push(at); at += size }
  return {
    total: at,
    start: (index: number) => starts[index]!,
    locate: (css: number) => { if (css < 0 || css >= at) return null; let i = 0; while (i + 1 < starts.length && starts[i + 1]! <= css) i++; return i },
  }
}

describe('axisBands', () => {
  it('cuts at index edges, never through a row that fits a page', () => {
    const a = axis(Array(10).fill(30))
    expect(axisBands(a, a.total, 100, 99)).toEqual([[0, 90], [90, 180], [180, 270], [270, 300]])
  })
  it('a band that fills its page exactly is one page', () => {
    const a = axis(Array(4).fill(25))
    expect(axisBands(a, a.total, 100, 99)).toEqual([[0, 100]])
    expect(axisBands(a, a.total, 50, 99)).toEqual([[0, 50], [50, 100]])
  })
  it('cuts through a cell wider than a page', () => {
    const a = axis([250, 20])
    expect(axisBands(a, a.total, 100, 99)).toEqual([[0, 100], [100, 200], [200, 270]])
  })
  it('prints only up to the given total', () => {
    const a = axis(Array(100).fill(20))
    expect(axisBands(a, 130, 100, 99)).toEqual([[0, 100], [100, 130]])
  })
  it('gives up past the page budget and on room that cannot advance', () => {
    const a = axis(Array(100).fill(20))
    expect(axisBands(a, a.total, 100, 5)).toBeUndefined()
    expect(axisBands(a, a.total, 100, 20)).toHaveLength(20)
    expect(axisBands(axis([1e9]), 1e9, 1e-13, 10)).toBeUndefined()
  })
  it('an empty axis or no room is one band', () => {
    expect(axisBands(axis([]), 0, 100, 9)).toEqual([[0, 0]])
    expect(axisBands(axis([10]), 10, 0, 9)).toEqual([[0, 10]])
  })
})
