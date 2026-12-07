// @vitest-environment node
/**
 * The text recorded for an equation drawn as paths folds only Office's automatic math italic (𝑥 → x, 𝜋 → π, ℎ → h):
 * a letter the author chose in another style (ℝ, 𝔽, 𝒜, 𝐯) is recorded and served as written, so a search for ℝ finds it.
 */
import { describe, expect, it } from 'vitest'
import { parseXml } from '../src/core/xml'
import { drawnEquationText } from '../src/docx/math-text'

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const drawn = (text: string) => drawnEquationText(parseXml(`<m:oMath ${M}><m:r><m:t>${text}</m:t></m:r></m:oMath>`))

describe('drawnEquationText folds the automatic math italic only', () => {
  it('folds italic Latin (with the ℎ hole) and italic Greek', () => {
    expect(drawn('𝑥𝐴𝑧ℎ')).toBe('xAzh')
    expect(drawn('𝜋𝛼𝛺')).toBe('παΩ')
  })

  it('keeps double-struck, fraktur, script, bold, sans-serif and monospace letters as written', () => {
    for (const kept of ['ℝ', 'ℕ', 'ℂ', '𝔽', '𝒜', 'ℒ', '𝐯', '𝟎', '𝖠', '𝚡', '𝝅', '𝔤']) expect(drawn(`${kept}`), kept).toBe(kept)
    expect(drawn('𝑥∈ℝ')).toBe('x∈ℝ')
  })
})
