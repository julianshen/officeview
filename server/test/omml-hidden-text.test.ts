/**
 * A Word equation drawn as paths (officeMath on) serves only what is drawn: an n-ary's hidden lower limit is not found
 * by search or copied, while its shown operand is. With officeMath off, Word's linear text (hidden limit included) is
 * shown and served as before.
 */
import { afterAll, describe, expect, it } from 'bun:test'
import JSZip from 'jszip'
import { Pool, type PoolTextJob } from '../src/pool'
import type { TextReply } from '../src/text/served'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
const ROOT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** ∑ from HIDLIM (hidden: m:subHide) to n of QVISK. */
const NARY = `<m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/></m:naryPr><m:sub>${mr('HIDLIM')}</m:sub><m:sup>${mr('n')}</m:sup><m:e>${mr('QVISK')}</m:e></m:nary></m:oMath>`

async function hiddenLimitDocx(): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body><w:p><w:r><w:t xml:space="preserve">Sum </w:t></w:r>${NARY}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
  return zip.generateAsync({ type: 'uint8array' })
}

const pools: Pool[] = []
afterAll(async () => { await Promise.all(pools.map((p) => p.dispose())) })

async function opened(officeMath: boolean) {
  const p = new Pool({ workers: 1, officeMath })
  pools.push(p)
  const docRef = `hidden-${officeMath ? 'on' : 'off'}`
  await p.open(docRef, await hiddenLimitDocx(), 'visible-only')
  const text = (job: Record<string, unknown>) => p.text('s1', { docRef, contentPolicy: 'visible-only', ...job } as PoolTextJob)
  const search = async (query: string) => (await text({ op: 'search', query, caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 }) as Extract<TextReply, { op: 'search' }>).matches.length
  const copy = async () => (await text({ op: 'copy', range: { all: true }, maxParagraphs: null, maxBytes: 1 << 20 }) as Extract<TextReply, { op: 'copy' }> & { text: string }).text
  return { search, copy }
}

describe('a hidden n-ary limit through the pool', () => {
  it('officeMath on: the hidden limit is not found or copied; the shown operand is', async () => {
    const { search, copy } = await opened(true)
    expect(await search('HIDLIM')).toBe(0)
    expect(await search('QVISK')).toBe(1)
    const copied = await copy()
    expect(copied).toContain('QVISK')
    expect(copied).not.toContain('HIDLIM')
  }, 60_000)

  it('officeMath off: Word\'s linear text is shown and served, hidden limit included', async () => {
    const { search, copy } = await opened(false)
    expect(await search('HIDLIM')).toBe(1)
    expect(await search('QVISK')).toBe(1)
    expect(await copy()).toContain('∑_(HIDLIM)^n QVISK')
  }, 60_000)
})
