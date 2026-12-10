/**
 * A streamed slideshow draws equations as math when the server's `officeMath` is on: the show is built from the deck
 * with each equation's saved picture replaced by its equation shapes, as the local slideshow is, so the plan's layers
 * hold the drawn equation and an animation on it targets it. Off, the layers keep the saved picture.
 */
import { afterAll, describe, expect, it } from 'bun:test'
import { createCanvas } from '@napi-rs/canvas'
import JSZip from 'jszip'
import { buildChartDocument } from '../../src/testdata/chart-gallery'
import { mainSeqXml, timingXmlOf } from '../../src/testdata/ooxml-builders'
import { decodePng } from '../src/mark/png'
import { DocumentHost } from '../src/render'
import type { ShowPlanJob } from '../src/show/build'

const GREEN = [0, 200, 0] as const
const picture = () => {
  const canvas = createCanvas(1, 1), ctx = canvas.getContext('2d')
  ctx.fillStyle = `rgb(${GREEN.join(',')})`
  ctx.fillRect(0, 0, 1, 1)
  return new Uint8Array(canvas.toBuffer('image/png'))
}
/** A one-slide deck whose equation (Choice shape id 2, saved picture id 2000) appears on click. */
async function deck(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await buildChartDocument('pptx', [{ name: 'eq', choice: 'omml', fallback: picture() }]))
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
  const spid = /<mc:Choice[\s\S]*?<p:cNvPr id="(\d+)"/.exec(xml)![1]
  const click = `<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`
  zip.file('ppt/slides/slide1.xml', xml.replace('</p:sld>', timingXmlOf(mainSeqXml([click])) + '</p:sld>'))
  return zip.generateAsync({ type: 'uint8array' })
}
const job: ShowPlanJob = { unitIndex: 0, scale: 1, motion: 'full', mark: { kind: 'fixed' }, strictMarks: false }

const hosts: DocumentHost[] = []
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })

/** The show plan of the deck's slide: how many layers it has, and the saved-picture and near-black pixels over all its assets. */
async function plan(options?: ConstructorParameters<typeof DocumentHost>[2]) {
  const host = new DocumentHost(undefined, undefined, options); hosts.push(host)
  const open = await host.open('deck', await deck(), 'full')
  const built = await host.showPlan(open.docKey, job)
  if ('refused' in built) throw new Error(`refused: ${built.refused}`)
  let green = 0, ink = 0
  for (const asset of built.assets) {
    const { rgba } = decodePng(asset.png)
    for (let i = 0; i < rgba.length; i += 4) {
      if (rgba[i + 3]! < 200) continue
      if (Math.abs(rgba[i]! - GREEN[0]) < 8 && Math.abs(rgba[i + 1]! - GREEN[1]) < 8 && Math.abs(rgba[i + 2]! - GREEN[2]) < 8) green++
      else if (rgba[i]! < 60 && rgba[i + 1]! < 60 && rgba[i + 2]! < 60) ink++
    }
  }
  return { anim: open.anim, layers: built.plan.layers.length, green, ink }
}

describe('equations in a streamed slideshow', () => {
  it('with officeMath, the animated equation is a layer of drawn math, not the saved picture', async () => {
    const shown = await plan({ officeMath: true })
    expect(shown.anim).toEqual([0])
    expect(shown.green).toBe(0)
    expect(shown.ink).toBeGreaterThan(50)
    expect(shown.layers).toBeGreaterThan(0)
  }, 120_000)

  it('without officeMath, the show keeps the saved picture', async () => {
    const shown = await plan()
    expect(shown.green).toBeGreaterThan(50)
  }, 120_000)

  it('with officeMath and a math font that cannot be read, the show keeps the saved picture', async () => {
    const shown = await plan({ officeMath: true, mathFontPath: '/nonexistent/math.otf' })
    expect(shown.green).toBeGreaterThan(50)
  }, 120_000)
})
