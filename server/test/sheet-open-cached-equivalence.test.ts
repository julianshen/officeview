/**
 * Large-open speed, Part A, Task 1 (spec A1, A1b): the proof that a tiles XLSX open may parse once, under
 * `valuePolicy: 'cached'`, instead of under the engine.
 *
 * A1. Today `DocumentHost.open` runs `detectAndParse(projected.pkg)` and a tiles open uses that parse for the sheet
 * names and `staticSheetSpec` of each sheet only. For every corpus XLSX and every sheet fixture (never
 * `oneMillionSort`, which Task 3 measures), under both content policies, the two parses must yield equal names and
 * equal specs. A file both parses refuse must be refused by the same error class and message; a file only one of them
 * refuses fails the test.
 *
 * A1b. The engine parse can throw where the cached parse does not, and `detectAndParse` checks the content types
 * before it reaches either. The audit is `docs/validation/large-open-speed-a.md#a1b`. Each case below opens through
 * `DocumentHost.open(..., { sheetMode: 'tiles' })` and pins what that open does TODAY, so the same cases guard the
 * change that makes the tiles open parse once: it must not turn a refusal into an open, nor an open into a refusal.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { readdirSync, readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import JSZip from 'jszip'
import { buildXlsx } from '../../src/testdata/ooxml-builders'
import { OfficePackage } from '../../src/core/zip'
import { detectAndParse } from '../../src/components/loadOfficeSource'
import { parseXlsx } from '../../src/xlsx/parse'
import { staticSheetSpec } from '../../src/render/paint'
import type { XlsxDocument } from '../../src/xlsx/types'
import { DocumentHost } from '../src/render'
import { admit, projectPackage } from '../src/policy'
import * as fixtures from './sheet-fixtures'
import { LABEL_CF_DXF, patchXlsx } from './sheet-fixtures'

const POLICIES = ['visible-only', 'full'] as const
type Policy = (typeof POLICIES)[number]

const hosts: DocumentHost[] = []
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })

type Outcome = { threw: false; doc: XlsxDocument } | { threw: true; cls: string; message: string }
async function attempt(parse: () => Promise<unknown>): Promise<Outcome> {
  try { return { threw: false, doc: await parse() as XlsxDocument } } catch (e) { return { threw: true, cls: (e as Error).constructor.name, message: (e as Error).message } }
}

/** What a tiles open does: the error class, refusal code and message of a rejection, or the sheets of an open. */
type Opened = { opened: true; sheets: string[] } | { opened: false; cls: string; code: string | undefined; message: string }
async function tilesOpen(name: string, bytes: Uint8Array, policy: Policy): Promise<Opened> {
  const host = new DocumentHost(); hosts.push(host)
  try {
    const o = await host.open(name, bytes, policy, { sheetMode: 'tiles' })
    for (const k of [...(host as unknown as { docs: Map<string, unknown> }).docs.keys()]) host.drop(k)
    return { opened: true, sheets: [...(o.sheets ?? [])] }
  } catch (e) {
    return { opened: false, cls: (e as Error).constructor.name, code: (e as { code?: string }).code, message: (e as Error).message }
  }
}

/** The sheet fixtures the proof covers: every zero-argument builder, plus the parameterised ones at the arguments their tests use. */
async function sheetFixtures(): Promise<Array<{ name: string; bytes: Uint8Array }>> {
  const out: Array<{ name: string; bytes: Uint8Array }> = []
  const add = async (name: string, build: () => Uint8Array | Promise<Uint8Array>) => {
    const bytes = await build()
    if (bytes[0] === 0x50 && bytes[1] === 0x4b) out.push({ name, bytes })
  }
  for (const [name, fn] of Object.entries(fixtures)) {
    if (typeof fn !== 'function' || fn.length !== 0 || name === 'oneMillionSort') continue
    await add(name, fn as () => Uint8Array | Promise<Uint8Array>)
  }
  await add('spillUnderShape(left)', () => fixtures.spillUnderShape('left'))
  await add('spillUnderShape(right)', () => fixtures.spillUnderShape('right'))
  await add('manyMerges(1000)', () => fixtures.manyMerges(1000))
  await add('manyMerges(70000)', () => fixtures.manyMerges(70_000, { perRow: 1000 }))
  await add('labelBesideShape(short)', () => fixtures.labelBesideShape('A2 label'))
  await add('labelBesideShape(long,rotated)', () => fixtures.labelBesideShape(fixtures.LONG_LABEL, { rotated: true }))
  for (const cf of Object.keys(LABEL_CF_DXF) as Array<keyof typeof LABEL_CF_DXF>) await add(`labelBesideShape(bold,${cf})`, () => fixtures.labelBesideShape(fixtures.BOLD_REACH_LABEL, { cf }))
  await add('cfLongColumn(fill)', () => fixtures.cfLongColumn('fill'))
  await add('cfLongColumn(top1-hidden)', () => fixtures.cfLongColumn('top1-hidden'))
  await add('layoutRow(rotated)', () => fixtures.layoutRow('rotated', 'rotated text'))
  await add('layoutRow(wrapped)', () => fixtures.layoutRow('wrapped', 'wrapped text that runs over several lines'))
  return out
}

describe('A1: the cached parse stands in for the engine parse (names and specs)', () => {
  test('every corpus XLSX and sheet fixture, under both policies', async () => {
    const dir = resolve(import.meta.dir, '../../corpus')
    const inputs: Array<{ name: string; bytes: Uint8Array }> = readdirSync(dir).filter((n) => n.toLowerCase().endsWith('.xlsx')).sort()
      .map((n) => ({ name: `corpus/${n}`, bytes: new Uint8Array(readFileSync(resolve(dir, n))) }))
    const corpusCount = inputs.length
    inputs.push(...await sheetFixtures())
    expect(corpusCount).toBeGreaterThanOrEqual(1)
    expect(inputs.length - corpusCount).toBeGreaterThanOrEqual(40)

    let compared = 0, sheets = 0
    const refused: string[] = [], unadmitted: string[] = [], projectionRefused: string[] = []
    for (const { name, bytes } of inputs) {
      for (const policy of POLICIES) {
        const admitted = admit(bytes)
        if (!admitted.ok) { unadmitted.push(`${name} (${policy})`); continue }
        // A projection refusal comes before either parse and is the same for both: the host refuses the open as unsupported-format.
        let projected: Awaited<ReturnType<typeof projectPackage>>
        try { projected = await projectPackage(await OfficePackage.load(bytes), admitted.format, policy) } catch (e) {
          projectionRefused.push(`${name} (${policy}): ${(e as Error).message.slice(0, 80)}`)
          expect({ name, policy, open: await tilesOpen(name, bytes, policy) }).toMatchObject({ name, policy, open: { opened: false, code: 'unsupported-format' } })
          continue
        }
        const engine = await attempt(() => detectAndParse(projected.pkg))
        const cached = await attempt(() => detectAndParse(projected.pkg, (p) => parseXlsx(p, { valuePolicy: 'cached' })))
        if (engine.threw || cached.threw) {
          // Both refuse, with the same class and message; one refusing alone is the failure A1 exists to catch.
          expect({ name, policy, threw: [engine.threw, cached.threw] }).toEqual({ name, policy, threw: [true, true] })
          const e = engine as Extract<Outcome, { threw: true }>, c = cached as Extract<Outcome, { threw: true }>
          expect({ name, policy, cls: c.cls, message: c.message }).toEqual({ name, policy, cls: e.cls, message: e.message })
          refused.push(`${name} (${policy}): ${e.cls}: ${e.message.slice(0, 80)}`)
          continue
        }
        const en = engine.doc, ca = cached.doc
        expect({ name, policy, names: ca.sheets.map((s) => s.name) }).toEqual({ name, policy, names: en.sheets.map((s) => s.name) })
        expect({ name, policy, specs: ca.sheets.map(staticSheetSpec) }).toEqual({ name, policy, specs: en.sheets.map(staticSheetSpec) })
        compared++
        sheets += en.sheets.length
      }
    }
    expect(compared).toBeGreaterThanOrEqual(1)
    console.log(`A1: ${inputs.length} xlsx (${corpusCount} corpus, ${inputs.length - corpusCount} fixtures) x 2 policies; ${compared} (file, policy) pairs compared over ${sheets} sheet(s); both parses refused: ${refused.join('; ') || 'none'}; not admitted: ${unadmitted.join(', ') || 'none'}; refused by projection (before either parse): ${projectionRefused.join('; ') || 'none'}`)
  }, 600_000)
})

// ---- A1b: open-time refusals, pinned through the host --------------------------------------------------------

const baseBook = () => buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }], [])
const CT = '[Content_Types].xml'
const OOXML = 'application/vnd.openxmlformats-officedocument.'

/** The workbook with `edit` applied to its content types. */
const withContentTypes = async (edit: (ct: string) => string, extra?: (zip: JSZip) => void) =>
  patchXlsx(await baseBook(), async (zip) => { zip.file(CT, edit(await zip.file(CT)!.async('string'))); extra?.(zip) })
/** An extra Override that names `type` for a part the format check (admit) does not look at: the workbook stays an admitted XLSX. */
const extraOverride = (type: string) => (ct: string) => ct.replace('</Types>', `<Override PartName="/xl/extra.xml" ContentType="${OOXML}${type}+xml"/></Types>`)

describe('A1b: open-time refusals stay at open (tiles mode)', () => {
  // Review Focus 3. detectAndParse picks the parser from the content types before the xlsx parser is ever consulted.
  describe('content types that name a word-processing main part on an admitted XLSX', () => {
    test('no word/document.xml: detectAndParse refuses with its docx parser\'s error', async () => {
      const bytes = await withContentTypes(extraOverride('wordprocessingml.document.main'))
      expect(admit(bytes).ok).toBe(true)
      for (const policy of POLICIES) {
        expect(await tilesOpen('docx-ct.xlsx', bytes, policy)).toEqual({ opened: false, cls: 'Error', code: undefined, message: 'word/document.xml missing — not a valid docx?' })
      }
    })
    test('with a word/document.xml: the docx parse succeeds and the open dies on the missing sheets', async () => {
      const bytes = await withContentTypes(extraOverride('wordprocessingml.document.main'), (zip) => {
        zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>hi</w:t></w:r></w:p></w:body></w:document>')
      })
      expect(admit(bytes).ok).toBe(true)
      for (const policy of POLICIES) {
        expect(await tilesOpen('docx-ct-part.xlsx', bytes, policy)).toEqual({ opened: false, cls: 'TypeError', code: undefined, message: "undefined is not an object (evaluating 'xlsx.sheets.map')" })
      }
    })
    test('a presentation main part named beside the workbook\'s is ignored: the xlsx check comes first', async () => {
      const bytes = await withContentTypes(extraOverride('presentationml.presentation.main'))
      expect(admit(bytes).ok).toBe(true)
      for (const policy of POLICIES) expect(await tilesOpen('pptx-ct.xlsx', bytes, policy)).toEqual({ opened: true, sheets: ['S'] })
    })
  })

  // The content-type checks detectAndParse repeats (its byte cap and its XML parse) run behind admit, which has
  // already refused the same input: the open is refused as unsupported-format before detectAndParse is reached.
  describe('content types admit refuses before detectAndParse reads them', () => {
    const cases: Array<[string, (ct: string) => string]> = [
      ['over the 1 MiB admission cap', (ct) => ct.replace('</Types>', `<!--${'x'.repeat(1.5 * 1024 * 1024)}--></Types>`)],
      ['malformed (unclosed root)', (ct) => ct.replace('</Types>', '')],
      ['a DOCTYPE with an entity', (ct) => ct.replace('<Types', '<!DOCTYPE Types [<!ENTITY e "x">]><Types')],
      ['trailing content after the root', (ct) => `${ct}<junk/>`],
    ]
    for (const [label, edit] of cases) {
      test(label, async () => {
        const bytes = await withContentTypes(edit)
        expect(admit(bytes).ok).toBe(false)
        for (const policy of POLICIES) {
          expect(await tilesOpen('ct.xlsx', bytes, policy)).toEqual({ opened: false, cls: 'RenderRefusal', code: 'unsupported-format', message: 'unsupported-format' })
        }
      })
    }
  })

  // The engine parse's only open-time throw is an unexpected exception from the formula evaluator (it catches its own
  // control-flow signals and turns formula errors into error values). No input found makes it throw; these are the
  // formulas that stress it hardest. Each opens today, so each must keep opening on the cached parse.
  describe('formulas that stress the evaluator open (no engine-only throw is reachable)', () => {
    const nest = (n: number) => `${'('.repeat(n)}1${')'.repeat(n)}`
    const forms: Array<[string, string]> = [
      ['nested parentheses, 100000 deep', nest(100_000)],
      ['a self reference', 'A1+1'],
      ['an unbounded LAMBDA recursion', 'LAMBDA(f,f(f))(LAMBDA(f,f(f)))'],
      ['an array of 2.4 trillion cells', 'SEQUENCE(1048576,16384)'],
      ['a full-sheet range sum', 'SUM(A2:XFD1048576)'],
      ['a 1500 x 1500 matrix product', 'MMULT(SEQUENCE(1500,1500),SEQUENCE(1500,1500))'],
      ['a one-gigabyte REPT', 'REPT("x",1000000000)'],
    ]
    for (const [label, formula] of forms) {
      test(label, async () => {
        const bytes = await patchXlsx(await buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', formula }] }] }], []), async (zip) => {
          const wb = await zip.file('xl/workbook.xml')!.async('string')
          zip.file('xl/workbook.xml', wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>'))
        })
        for (const policy of POLICIES) expect(await tilesOpen('stress.xlsx', bytes, policy)).toEqual({ opened: true, sheets: ['S'] })
      })
    }
    test('a 50000-link dependency chain', async () => {
      const rows = Array.from({ length: 50_000 }, (_, i) => ({ r: i + 1, cells: [{ ref: `A${i + 1}`, formula: i === 0 ? '1' : `A${i}+1` }] }))
      const bytes = await buildXlsx([{ name: 'S', rows }], [])
      for (const policy of POLICIES) expect(await tilesOpen('chain.xlsx', bytes, policy)).toEqual({ opened: true, sheets: ['S'] })
    })
  })
})
