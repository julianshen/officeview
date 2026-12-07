/** The text the server records and serves for a PowerPoint or Excel equation drawn as paths is the text that is drawn. */
import { afterAll, describe, expect, it } from 'bun:test'
import JSZip from 'jszip'
import { createCanvas } from '@napi-rs/canvas'
import { buildChartDocument } from '../../src/testdata/chart-gallery'
import { Pool, type PoolTextJob } from '../src/pool'
import type { TextReply } from '../src/text/served'

const picture = () => {
  const canvas = createCanvas(1, 1), ctx = canvas.getContext('2d')
  ctx.fillStyle = 'rgb(0,200,0)'
  ctx.fillRect(0, 0, 1, 1)
  return new Uint8Array(canvas.toBuffer('image/png'))
}
/** The gallery's equation (E=mc²), as the gallery writes it into its Choice. */
const GALLERY_OMML = '<m:oMathPara><m:oMath><m:r><m:t>E</m:t></m:r><m:r><m:t>=</m:t></m:r><m:r><m:t>m</m:t></m:r><m:sSup><m:e><m:r><m:t>c</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></m:oMathPara>'

/** A gallery document of `format` whose one equation Choice holds `omml` instead of E=mc². */
async function withEquation(format: 'pptx' | 'xlsx', omml: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await buildChartDocument(format, [{ name: 'eq', choice: 'omml', fallback: picture() }]))
  const path = format === 'pptx' ? 'ppt/slides/slide1.xml' : 'xl/drawings/drawing1.xml'
  const xml = await zip.file(path)!.async('string')
  if (!xml.includes(GALLERY_OMML)) throw new Error(`the gallery's equation is not in ${path}`)
  zip.file(path, xml.replace(GALLERY_OMML, omml))
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }))
}

const pools: Pool[] = []
afterAll(async () => { await Promise.all(pools.map((p) => p.dispose())) })
async function opened(bytes: Uint8Array, docRef: string) {
  const p = new Pool({ workers: 1, officeMath: true })
  pools.push(p)
  const open = await p.open(docRef, bytes, 'visible-only')
  const search = async (query: string) => (await p.text('s1', { docRef, contentPolicy: 'visible-only', op: 'search', query, caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 } as PoolTextJob) as Extract<TextReply, { op: 'search' }>).matches.length
  return { open, search }
}

/** A sum whose lower limit is hidden (`m:subHide`): drawn as ∑ with its upper limit n over the body. */
const HIDDEN_LOWER = '<m:oMathPara><m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/></m:naryPr><m:sub><m:r><m:t>HIDDENLIM</m:t></m:r></m:sub><m:sup><m:r><m:t>UPPERLIM</m:t></m:r></m:sup><m:e><m:r><m:t>BODYTERM</m:t></m:r></m:e></m:nary></m:oMath></m:oMathPara>'
const HIDDEN_UPPER = HIDDEN_LOWER.replace('<m:subHide m:val="1"/>', '<m:supHide/>')

describe('an n-ary equation with a hidden limit, drawn as paths (officeMath on)', () => {
  for (const format of ['pptx', 'xlsx'] as const) {
    it(`${format}: the hidden lower limit is not searchable; the drawn limit and body are`, async () => {
      const { open, search } = await opened(await withEquation(format, HIDDEN_LOWER), `hidden-lower-${format}`)
      expect(open.mathDiagnostics).toBeUndefined()
      expect(await search('BODYTERM')).toBe(1)
      expect(await search('UPPERLIM')).toBe(1)
      expect(await search('HIDDENLIM')).toBe(0)
    }, 120_000)
  }

  it('pptx: a hidden upper limit (m:supHide with no val) is not searchable either', async () => {
    const { open, search } = await opened(await withEquation('pptx', HIDDEN_UPPER.replace('HIDDENLIM', 'LOWERLIM').replace('UPPERLIM', 'HIDDENLIM')), 'hidden-upper')
    expect(open.mathDiagnostics).toBeUndefined()
    expect(await search('BODYTERM')).toBe(1)
    expect(await search('LOWERLIM')).toBe(1)
    expect(await search('HIDDENLIM')).toBe(0)
  }, 120_000)
})
