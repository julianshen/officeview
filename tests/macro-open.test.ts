import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { classifyContentTypes, sniffPackage } from '../src/core/package-sniff'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant, MAIN_TYPES, type MacroVariant } from '../src/testdata/macro-fixtures'

const base = {
  d: () => buildDocx([{ runs: [{ text: 'Hello macro' }] }]),
  x: () => buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }]),
  p: () => buildPptx([{ paragraphs: [{ runs: [{ text: 'Hi' }] }] }]),
}
const kindOf = { d: 'docx', x: 'xlsx', p: 'pptx' } as const
const shapeOf = (doc: object) => ('sections' in doc ? 'docx' : 'sheets' in doc ? 'xlsx' : 'slideWidthEmu' in doc ? 'pptx' : 'other')
/** The parse clock differs between two parses and `macros` is the variant's own; everything else must match. */
const stable = (doc: object) => JSON.stringify(doc, (key, value) => (key === 'epochNowMs' ? 0 : key === 'macros' ? undefined : value))
const variants = Object.keys(MAIN_TYPES) as MacroVariant[]

describe('macro-enabled, template and show packages open as their base format', () => {
  for (const variant of variants) {
    const letter = variant[0] as 'd' | 'x' | 'p'
    it(`${variant} parses to the same model as the plain file`, async () => {
      const plain = await base[letter]()
      const bytes = await asVariant(plain, variant)
      const doc = await detectAndParse(await OfficePackage.load(bytes))
      const ref = await detectAndParse(await OfficePackage.load(plain))
      expect(shapeOf(doc)).toBe(kindOf[letter])
      expect(stable(doc)).toBe(stable(ref))
    })
    it(`${variant} is classified from its content type alone`, () => {
      const ct = `<Types><Override PartName="/custom/main.xml" ContentType="${MAIN_TYPES[variant]}"/></Types>`
      expect(classifyContentTypes(ct, () => false)).toBe(kindOf[letter])
    })
    it(`${variant} is hinted from a download prefix`, async () => {
      const bytes = await asVariant(await base[letter](), variant)
      expect(sniffPackage(bytes.subarray(0, 64 * 1024))).toBe(kindOf[letter])
    })
  }
})
