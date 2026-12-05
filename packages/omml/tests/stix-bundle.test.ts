import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { stixTwoMathUrl } from '../src/stix'

const FONT_SHA256 = '3a5f3f26f40d5698b3c62dd085d48d6663696a3f80825aab8b553d5097518e8c'
const FONT_BYTES = 838_652
const OFL_SHA256 = '0c8825913b60d858aacdb33c4ca6660a7d64b0d6464702efbb19313f5765861a'

const fonts = new URL('../fonts/', import.meta.url)
const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')

describe('bundled STIX Two Math', () => {
  const font = readFileSync(new URL('STIXTwoMath-Regular.otf', fonts))
  const provenance = JSON.parse(readFileSync(new URL('PROVENANCE.json', fonts), 'utf8'))

  it('is v2.13 b171 with the pinned hash and size', () => {
    expect(font.length).toBe(FONT_BYTES)
    expect(sha256(font)).toBe(FONT_SHA256)
  })

  it('PROVENANCE.json records the same file', () => {
    expect(provenance).toMatchObject({ version: '2.13 b171', tag: 'v2.13b171', sha256: FONT_SHA256, bytes: FONT_BYTES, license: 'OFL-1.1', licenseSha256: OFL_SHA256 })
    expect(provenance.url).toBe('https://raw.githubusercontent.com/stipub/stixfonts/v2.13b171/fonts/static_otf/STIXTwoMath-Regular.otf')
  })

  it('ships the OFL licence from the same tag', () => {
    expect(sha256(readFileSync(new URL('OFL.txt', fonts)))).toBe(OFL_SHA256)
  })

  it('stixTwoMathUrl() resolves to the bundled file', () => {
    expect(fileURLToPath(stixTwoMathUrl().href)).toBe(fileURLToPath(new URL('STIXTwoMath-Regular.otf', fonts)))
  })

  it('the three oracle fixtures were generated from this font', () => {
    for (const name of ['metrics', 'outlines', 'math']) {
      const fixture = JSON.parse(readFileSync(new URL(`fixtures/stix-oracle-${name}.json`, new URL('./', import.meta.url)), 'utf8'))
      expect(fixture.fontSha256, name).toBe(FONT_SHA256)
      expect(fixture.generator, name).toMatch(/^fontTools \d+\.\d+\.\d+$/)
    }
  })
})
