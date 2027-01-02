import { describe, expect, it } from 'vitest'
import { measuredEdges } from '../src/core/measured-edges'

/** A stand-in measurer: `i` and `l` are 2 wide, every other unit 10. */
const widthOf = (t: string) => Array.from(t).reduce((w, c) => w + (c === 'i' || c === 'l' ? 2 : 10), 0)

describe('measuredEdges', () => {
  it('places each unit where the text before it ends', () => {
    expect(Array.from(measuredEdges('Mil', widthOf)!)).toEqual([0, 10, 10, 12, 12, 14])
  })
  it('stretches to the recorded band', () => {
    expect(Array.from(measuredEdges('Mi', widthOf, 2)!)).toEqual([0, 20, 20, 24])
  })
  it('gives the units of one grapheme the same edges', () => {
    // A surrogate pair, and a letter with a combining mark.
    const e = Array.from(measuredEdges('a\u{1F600}e\u0301', (t) => t.length * 10)!)
    expect(e.slice(2, 4)).toEqual(e.slice(4, 6))
    expect(e.slice(6, 8)).toEqual(e.slice(8, 10))
  })
  it('leaves right-to-left text, and text too long to measure, to the caller', () => {
    expect(measuredEdges('\u05e9\u05dc\u05d5\u05dd', widthOf)).toBeUndefined()
    // Adlam: right-to-left letters outside the basic plane.
    expect(measuredEdges('\u{1E900}\u{1E901}', widthOf)).toBeUndefined()
    expect(measuredEdges('a'.repeat(2001), widthOf)).toBeUndefined()
    expect(measuredEdges('', widthOf)).toBeUndefined()
  })
})
