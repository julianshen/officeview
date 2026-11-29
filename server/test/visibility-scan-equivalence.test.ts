import { expect, test } from 'bun:test'
import JSZip from 'jszip'
import { OfficePackage } from '../../src/core/zip'
import { oracleInputs, type OracleInput } from '../../scripts/large-open-speed/capture-projection-oracle'
import { projectPackageForTests } from '../src/policy'
import { attr, filterChildren, local, readTree, type Context, type Node } from '../src/policy/tree'
import { scanVisibility } from '../src/policy/visibility-scan'
import { hiddenPivotCache } from './sheet-fixtures'

// Large-open-speed B4: `scanVisibility` must flag and remove exactly what it did before it stopped
// copying per node. `frozenScan` is the algorithm as of acd3c22e, verbatim; every case runs it and
// today's scan on separate clones of the same trees and compares diagnostics (in order), the
// resulting trees, the marked parts and any thrown message.
const frozenDrawable = new Set(['r', 'wsp', 'wgp', 'sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp', 'drawing', 'c', 'row', 'oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor'])
function frozenUnsafe(key: string, value: string): boolean {
  const v = value.trim().toLowerCase()
  if (['hidden', 'vanish', 'specVanish', 'webHidden'].includes(key)) return !['0', 'false', 'off'].includes(v)
  if (['show', 'visible'].includes(key)) return !['1', 'true', 'on', 'show', 'visible'].includes(v)
  if (['visibility', 'state'].includes(key)) return !['visible', 'show'].includes(v)
  return false
}
function frozenScan(ctx: Context): void {
  for (const [part, root] of ctx.parts) {
    const removals = new Set<Node>()
    const visit = (n: Node, ancestors: Node[]) => {
      if (!ctx.handled.has(n)) {
        const flags = Object.entries(n.attrs).filter(([k, v]) => k !== 'xmlns' && !k.startsWith('xmlns:') && frozenUnsafe(local(k), v))
        if (['vanish', 'specVanish', 'webHidden'].includes(local(n.name)) && frozenUnsafe(local(n.name), attr(n, 'val') ?? '1')) flags.push([n.name, attr(n, 'val') ?? '1'])
        for (const [key, value] of flags) {
          const target = [...ancestors, n].reverse().find((a) => frozenDrawable.has(local(a.name)))
          if (!target) throw new Error(`unsupported-format: unowned visibility flag ${n.name} ${key}=${value} in ${part}`)
          removals.add(target); ctx.diagnostics.push({ code: 'hidden-unrecognised', part, element: n.name, attr: key, value })
        }
      }
      for (const child of n.children) visit(child, [...ancestors, n])
    }; visit(root, [])
    const prune = (n: Node) => { filterChildren(ctx, part, n, (c) => !removals.has(c)); n.children.forEach(prune) }; if (removals.size) prune(root)
  }
}

/** Which nodes (by pre-order index within their part) start out handled. */
type Handled = (index: number, n: Node) => boolean
type Outcome = { thrown?: string; diagnostics: string; changed: string[]; trees: string }

const clone = (n: Node): Node => ({ name: n.name, attrs: { ...n.attrs }, children: n.children.map(clone), ...(n.text === undefined ? {} : { text: n.text }) })
function run(scan: (ctx: Context) => void, parts: ReadonlyMap<string, Node>, handled: Handled): Outcome {
  const copy = new Map<string, Node>(), set = new WeakSet<Node>()
  for (const [path, tree] of parts) {
    const c = clone(tree); copy.set(path, c)
    let i = 0; const mark = (n: Node) => { if (handled(i++, n)) set.add(n); n.children.forEach(mark) }; mark(c)
  }
  const ctx: Context & { changed: Set<string> } = { parts: copy, diagnostics: [], handled: set, changed: new Set(), dropPart() { throw new Error('scanVisibility never drops a part') } }
  let thrown: string | undefined
  try { scan(ctx) } catch (error) { thrown = error instanceof Error ? `${error.constructor.name}: ${error.message}` : `non-error: ${String(error)}` }
  return { thrown, diagnostics: JSON.stringify(ctx.diagnostics), changed: [...ctx.changed], trees: JSON.stringify([...copy]) }
}

const none: Handled = () => false
const everyThird: Handled = (i) => i % 3 === 1
const handlings: Array<[string, Handled]> = [['none', none], ['every-third', everyThird]]

type Tally = { runs: number; thrown: number; flagged: number; pruned: number }
/** Runs both scans over `parts` as a whole and over each part alone (a refusal stops the whole scan), under each handling. */
function compare(label: string, parts: ReadonlyMap<string, Node>, tally: Tally): void {
  const sets: Array<[string, ReadonlyMap<string, Node>]> = [['all', parts], ...[...parts].map(([p, t]): [string, ReadonlyMap<string, Node>] => [p, new Map([[p, t]])])]
  for (const [scope, set] of sets) for (const [hname, handled] of handlings) {
    const want = run(frozenScan, set, handled), got = run(scanVisibility, set, handled), where = `${label} [${scope}] handled=${hname}`
    expect(got.thrown, `${where}: thrown`).toBe(want.thrown)
    expect(got.diagnostics, `${where}: diagnostics`).toBe(want.diagnostics)
    expect(got.changed, `${where}: changed`).toEqual(want.changed)
    expect(got.trees === want.trees, `${where}: trees differ`).toBe(true)
    tally.runs++; if (want.thrown) tally.thrown++; if (want.diagnostics !== '[]') tally.flagged++; if (want.changed.length) tally.pruned++
  }
}

/** Every XML part as `readTree` reads it, before any projector (so every hidden flag is still there). */
async function rawTrees(bytes: Uint8Array): Promise<Map<string, Node> | undefined> {
  let pkg: OfficePackage
  try { pkg = await OfficePackage.load(bytes) } catch { return undefined }
  const parts = new Map<string, Node>()
  for (const path of pkg.paths()) {
    if (!/\.(?:xml|rels)$/i.test(path)) continue
    const data = await pkg.bytes(path); if (!data) continue
    try { parts.set(path, readTree(new TextDecoder('utf-8', { fatal: true }).decode(data))) } catch { /* the strip refuses this part before any scan */ }
  }
  return parts
}
/** The surviving trees at the end of the projection (after the projectors and the scan). */
async function projectedTrees(input: OracleInput): Promise<Map<string, Node> | undefined> {
  let parts: Map<string, Node> | undefined
  try { await projectPackageForTests(await OfficePackage.load(input.bytes()), input.kind, { onTrees(p) { parts = new Map(p) } }) } catch { return undefined }
  return parts
}

async function inputsCompare(inputs: OracleInput[]): Promise<Tally> {
  const tally: Tally = { runs: 0, thrown: 0, flagged: 0, pruned: 0 }
  for (const input of inputs) {
    const raw = await rawTrees(input.bytes()); if (raw) compare(`${input.id} raw`, raw, tally)
    const projected = await projectedTrees(input); if (projected) compare(`${input.id} projected`, projected, tally)
  }
  return tally
}

test('scanVisibility matches the frozen scan on every oracle input (raw and projected trees)', async () => {
  const tally = await inputsCompare(await oracleInputs())
  console.log(`[visibility-scan-equivalence] oracle inputs: ${JSON.stringify(tally)}`)
  expect(tally.runs).toBeGreaterThan(0)
  expect(tally.thrown).toBeGreaterThan(0)
  expect(tally.flagged).toBeGreaterThan(0)
  expect(tally.pruned).toBeGreaterThan(0)
}, 600000)

// A book whose projection reaches the unknown-flag prune: an unknown `visibility` on a row and a
// `hidden` picture inside a drawing anchor, beside the committed hidden pivot fixture.
async function pruneBook(): Promise<Uint8Array> {
  const SS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rels = (items: string[]) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>')
  zip.file('_rels/.rels', rels([`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`]))
  zip.file('xl/workbook.xml', `<?xml version="1.0"?><workbook ${SS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', rels([`<Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>`, `<Relationship Id="rId9" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`]))
  zip.file('xl/sharedStrings.xml', `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>USED</t></si><si><t>ONLY-IN-UNKNOWN-ROW</t></si></sst>`)
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0"?><worksheet ${SS}><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2" visibility="collapsed"><c r="A2" t="s"><v>1</v></c></row><row r="3"><c r="A3" show=" OFF "><v>3</v></c></row></sheetData><drawing r:id="d1"/></worksheet>`)
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels([`<Relationship Id="d1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/>`]))
  const pic = (id: number, hidden: string) => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="p"${hidden}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:spPr/></xdr:pic>`
  const anchor = (id: number, hidden = '') => `<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/>${pic(id, hidden)}<xdr:clientData/></xdr:oneCellAnchor>`
  zip.file('xl/drawings/drawing1.xml', `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchor(2)}${anchor(3, ' hidden="1"')}${anchor(4, ' hidden="false"')}</xdr:wsDr>`)
  zip.file('xl/styles.xml', '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="1"><xf numFmtId="0"/></cellXfs></styleSheet>')
  return zip.generateAsync({ type: 'uint8array' })
}

test('scanVisibility matches the frozen scan on inputs whose projection reaches the prune', async () => {
  const book = await pruneBook(), pivot = await hiddenPivotCache()
  const inputs: OracleInput[] = [{ id: 'prune-book', kind: 'xlsx', bytes: () => book }, { id: 'hidden-pivot', kind: 'xlsx', bytes: () => pivot }]
  // The prune is reached by the real projection, not only by the raw-tree runs.
  const projected = await projectedTrees(inputs[0])
  expect(projected).toBeDefined()
  expect(JSON.stringify(projected!.get('xl/worksheets/sheet1.xml'))).not.toContain('ONLY-IN-UNKNOWN-ROW')
  const tally = await inputsCompare(inputs)
  console.log(`[visibility-scan-equivalence] prune inputs: ${JSON.stringify(tally)}`)
  expect(tally.pruned).toBeGreaterThan(0)
}, 120000)

const el = (name: string, attrs: Record<string, string> = {}, children: Node[] = []): Node => ({ name, attrs, children })
const doc = (root: Node): Node => ({ name: '#document', attrs: {}, children: [root] })
const text = (t: string): Node => ({ name: '#text', attrs: {}, children: [], text: t })

test('scanVisibility matches the frozen scan on hand-built trees (each flag kind, nesting, handled, refusal order)', () => {
  const tally: Tally = { runs: 0, thrown: 0, flagged: 0, pruned: 0 }
  const cases: Array<[string, Map<string, Node>]> = [
    // Every key class and value spelling, on drawables and inside them.
    ['keys', new Map([['p1', doc(el('w:body', { xmlns: 'x', 'xmlns:w': 'y' }, [
      el('w:r', {}, [el('w:rPr', {}, [el('w:vanish'), el('w:specVanish', { 'w:val': '0' }), el('w:webHidden', { 'w:val': ' FALSE ' })]), el('w:t', {}, [text('a')])]),
      el('w:r', {}, [el('w:rPr', {}, [el('w:vanish', { 'w:val': 'off' }), el('w:specVanish', { 'w:val': 'true' })])]),
      el('p:sp', { hidden: '1', show: '0', visible: 'TRUE', 'x:visibility': 'collapsed', state: ' Visible ' }, [el('p:txBody')]),
      el('a:grpSp', {}, [el('p:pic', { 'a:show': 'show' }), el('p:cxnSp', { show: 'no' }), el('graphicFrame', {}, [el('inner', { webHidden: '' })])]),
      el('row', { hidden: 'false', Hidden: '1', 'xmlns:hidden': '1', xmlnsfoo: 'hidden' }, [el('c', { vanish: 'on' }), el('c', { specVanish: '0', visibility: 'show' })]),
      el('twoCellAnchor', {}, [el('a', {}, [el('b', {}, [el('c:x', { state: 'hidden' })])])]),
      el('absoluteAnchor', {}, [el('oneCellAnchor', { visible: 'false' }, [el('drawing', {}, [el('wsp', { hidden: 'yes' }, [el('wgp', {}, [el('vanish', { val: '1', hidden: '1' })])])])])]),
    ]))]])],
    // A flag on a node that is itself the drawable, and nested removals (the inner one is under an outer removal).
    ['nested', new Map([['p', doc(el('sp', { hidden: '1' }, [el('sp', { hidden: '1' }), el('pic', {}, [el('nv', { hidden: 'true' })])]))]])],
    // An unowned flag refuses; the first part's prune has already run; diagnostics so far stay.
    ['refusal-after-prune', new Map([
      ['a', doc(el('root', {}, [el('row', { hidden: '1' }), el('row')]))],
      ['b', doc(el('root', {}, [el('row', { hidden: '1' }), el('pane', { 'x:state': 'hidden', show: '0' }), el('row', { hidden: '1' })]))],
      ['c', doc(el('root', {}, [el('row', { hidden: '1' })]))],
    ])],
    // An element flag with no drawable owner refuses with the element's name as the key.
    ['element-refusal', new Map([['d', doc(el('w:rPr', {}, [el('w:specVanish', { 'w:val': 'ON' })]))]])],
    // No flags at all: the prune never runs and nothing is marked.
    ['clean', new Map([['e', doc(el('root', { hidden: '0', show: '1', state: 'visible' }, [el('row', {}, [el('c', {}, [text('x')])])]))]])],
  ]
  for (const [label, parts] of cases) compare(label, parts, tally)
  // Handled nodes are skipped but their children are still scanned.
  const kept = new Map([['h', doc(el('row', { hidden: '1' }, [el('c', { hidden: '1' })]))]])
  for (const handled of [(i: number) => i === 1, (i: number) => i === 2, (i: number) => i >= 1] as Handled[]) {
    const want = run(frozenScan, kept, handled), got = run(scanVisibility, kept, handled)
    expect(got).toEqual(want); tally.runs++
  }
  expect(tally.thrown).toBeGreaterThan(0)
  expect(tally.pruned).toBeGreaterThan(0)
})
