/**
 * Generates the sample documents the website (site/) shows in its demos and
 * playground, into site/public/samples/. Every file is written by this script
 * (or by the repo's own test-data builders), so the site ships no third-party
 * documents and the samples can be regenerated at any time:
 *
 *   bun scripts/build-site-samples.ts
 *
 * The documents are fictional ("Halcyon Instruments"); the numbers are made up.
 */
import JSZip from 'jszip'
import { deflateSync } from 'node:zlib'
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { buildPptxDeck, mainSeqXml, timingXmlOf, type PptxShapeSpec, type PptxSlideSpec } from '../src/testdata/ooxml-builders'
import { buildOdt, odfBulletListStyle, odfWriterHeadingStyles } from '../src/testdata/odf-builders'
import { chartGallery } from '../src/testdata/chart-gallery'

const OUT = fileURLToPath(new URL('../site/public/samples/', import.meta.url))

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

// ---------------------------------------------------------------------------
// PNG (for the report's figure and the RTF picture)
// ---------------------------------------------------------------------------

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})
function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff
  for (const b of bytes) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}
function pngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length)
  const view = new DataView(out.buffer)
  view.setUint32(0, data.length)
  const typeAndData = new Uint8Array(4 + data.length)
  typeAndData.set(new TextEncoder().encode(type))
  typeAndData.set(data, 4)
  out.set(typeAndData, 4)
  view.setUint32(8 + data.length, crc32(typeAndData))
  return out
}

/** A tiny RGB raster with rectangle fills, encoded as PNG. */
class Raster {
  readonly px: Uint8Array
  constructor(readonly width: number, readonly height: number, background: string) {
    this.px = new Uint8Array(width * height * 3)
    this.rect(0, 0, width, height, background)
  }
  rect(x: number, y: number, w: number, h: number, hex: string): void {
    const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16))
    for (let yy = Math.max(0, Math.round(y)); yy < Math.min(this.height, Math.round(y + h)); yy++) {
      for (let xx = Math.max(0, Math.round(x)); xx < Math.min(this.width, Math.round(x + w)); xx++) {
        const i = (yy * this.width + xx) * 3
        this.px[i] = r; this.px[i + 1] = g; this.px[i + 2] = b
      }
    }
  }
  png(): Uint8Array {
    const ihdr = new Uint8Array(13)
    const v = new DataView(ihdr.buffer)
    v.setUint32(0, this.width)
    v.setUint32(4, this.height)
    ihdr.set([8, 2, 0, 0, 0], 8) // 8-bit RGB
    const raw = new Uint8Array(this.height * (1 + this.width * 3))
    for (let y = 0; y < this.height; y++) raw.set(this.px.subarray(y * this.width * 3, (y + 1) * this.width * 3), y * (1 + this.width * 3) + 1)
    const parts = [new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]), pngChunk('IHDR', ihdr), pngChunk('IDAT', new Uint8Array(deflateSync(raw))), pngChunk('IEND', new Uint8Array())]
    const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
    let at = 0
    for (const p of parts) { out.set(p, at); at += p.length }
    return out
  }
}

/** Quarterly revenue bars by region (the report's Figure 1). */
function revenueFigure(): Uint8Array {
  const r = new Raster(1200, 520, 'FFFFFF')
  const colors = ['0F4C81', '2E86C1', '85C1E9']
  const data = [[4.2, 3.1, 2.0], [4.8, 3.4, 2.3], [5.6, 3.9, 2.6], [6.1, 4.4, 3.1]]
  for (let g = 0; g <= 4; g++) r.rect(80, 460 - g * 100, 1080, 2, 'E5E8EC')
  data.forEach((quarter, q) => {
    quarter.forEach((value, s) => {
      const h = value * 62
      r.rect(140 + q * 260 + s * 58, 460 - h, 48, h, colors[s])
    })
  })
  r.rect(80, 460, 1080, 3, '8A94A6')
  return r.png()
}

/** A small logo mark for the RTF letterhead. */
function logoMark(): Uint8Array {
  const r = new Raster(96, 96, 'FFFFFF')
  r.rect(8, 8, 80, 80, '0F4C81')
  r.rect(24, 24, 14, 48, 'FFFFFF')
  r.rect(58, 24, 14, 48, 'FFFFFF')
  r.rect(24, 42, 48, 12, 'FFFFFF')
  return r.png()
}

// ---------------------------------------------------------------------------
// Word: a multi-page quarterly business review
// ---------------------------------------------------------------------------

type Run = string | { text: string; b?: boolean; i?: boolean; color?: string; sz?: number; field?: string }

function runXml(run: Run): string {
  const r = typeof run === 'string' ? { text: run } : run
  const rPr = `<w:rPr>${r.b ? '<w:b/>' : ''}${r.i ? '<w:i/>' : ''}${r.color ? `<w:color w:val="${r.color}"/>` : ''}${r.sz ? `<w:sz w:val="${r.sz}"/>` : ''}</w:rPr>`
  if (r.field) {
    return `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rPr}<w:instrText xml:space="preserve"> ${r.field} </w:instrText></w:r>` +
      `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rPr}<w:t>${esc(r.text)}</w:t></w:r><w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`
  }
  return `<w:r>${rPr}<w:t xml:space="preserve">${esc(r.text)}</w:t></w:r>`
}

function para(runs: Run[], opts: { style?: string; align?: string; num?: [numId: number, ilvl: number]; after?: number; before?: number; keepNext?: boolean } = {}): string {
  const pPr = [
    opts.style ? `<w:pStyle w:val="${opts.style}"/>` : '',
    opts.keepNext ? '<w:keepNext/>' : '',
    opts.num ? `<w:numPr><w:ilvl w:val="${opts.num[1]}"/><w:numId w:val="${opts.num[0]}"/></w:numPr>` : '',
    opts.after !== undefined || opts.before !== undefined ? `<w:spacing${opts.before !== undefined ? ` w:before="${opts.before}"` : ''}${opts.after !== undefined ? ` w:after="${opts.after}"` : ''}/>` : '',
    opts.align ? `<w:jc w:val="${opts.align}"/>` : '',
  ].join('')
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs.map(runXml).join('')}</w:p>`
}

interface Cell { runs: Run[]; fill?: string; align?: string; span?: number }

function table(widths: number[], rows: Cell[][], opts: { header?: boolean; band?: string } = {}): string {
  const border = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="C9D1DC"/>`
  const tblPr = `<w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/>` +
    `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(border).join('')}</w:tblBorders>` +
    `<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="110" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="110" w:type="dxa"/></w:tblCellMar></w:tblPr>`
  const grid = `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
  const body = rows.map((cells, ri) => {
    const header = opts.header && ri === 0
    const trPr = header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''
    let col = 0
    const tcs = cells.map((c) => {
      const w = widths.slice(col, col + (c.span ?? 1)).reduce((a, b) => a + b, 0)
      col += c.span ?? 1
      const fill = c.fill ?? (header ? '0F4C81' : opts.band && ri % 2 === 0 ? opts.band : undefined)
      const runs = header ? c.runs.map((r) => (typeof r === 'string' ? { text: r, b: true, color: 'FFFFFF' } : { ...r, b: true, color: 'FFFFFF' })) : c.runs
      return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${c.span ? `<w:gridSpan w:val="${c.span}"/>` : ''}${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>` +
        para(runs, { align: c.align, after: 0 }) + '</w:tc>'
    }).join('')
    return `<w:tr>${trPr}${tcs}</w:tr>`
  }).join('')
  return `<w:tbl>${tblPr}${grid}${body}</w:tbl>`
}

function inlinePicture(rid: string, cx: number, cy: number, name: string): string {
  return `<w:p><w:pPr><w:spacing w:before="120" w:after="60"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="${esc(name)}"/>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="${esc(name)}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
}

async function reportDocx(): Promise<Uint8Array> {
  const H1 = (t: string) => para([t], { style: 'Heading1', keepNext: true })
  const H2 = (t: string) => para([t], { style: 'Heading2', keepNext: true })
  const P = (...runs: Run[]) => para(runs)
  const bullet = (...runs: Run[]) => para(runs, { num: [1, 0], after: 60 })
  const step = (...runs: Run[]) => para(runs, { num: [2, 0], after: 60 })
  const money = (n: number) => `$${n.toFixed(1)}M`

  const regions: Array<[string, number[]]> = [['North America', [4.2, 4.8, 5.6, 6.1]], ['Europe', [3.1, 3.4, 3.9, 4.4]], ['Asia Pacific', [2.0, 2.3, 2.6, 3.1]]]
  const revenueRows: Cell[][] = [
    ['Region', 'Q4 2025', 'Q1 2026', 'Q2 2026', 'Q3 2026', 'Change'].map((t, i) => ({ runs: [t], align: i ? 'right' : undefined })),
    ...regions.map(([name, v]) => [
      { runs: [name] },
      ...v.map((n) => ({ runs: [money(n)], align: 'right' })),
      { runs: [{ text: `+${Math.round(((v[3] - v[0]) / v[0]) * 100)}%`, color: '107C41', b: true }], align: 'right' },
    ]),
    [
      { runs: [{ text: 'Total', b: true }], fill: 'E8EEF6' },
      ...[0, 1, 2, 3].map((q) => ({ runs: [{ text: money(regions.reduce((s, [, v]) => s + v[q], 0)), b: true }], align: 'right', fill: 'E8EEF6' })),
      { runs: [{ text: '+47%', b: true, color: '107C41' }], align: 'right', fill: 'E8EEF6' },
    ],
  ]

  const milestones: Cell[][] = [
    ['Milestone', 'Owner', 'Due', 'Status'].map((t) => ({ runs: [t] })),
    [{ runs: ['Field calibration kit GA'] }, { runs: ['Hardware'] }, { runs: ['Oct 14'] }, { runs: [{ text: 'Shipped', color: '107C41', b: true }] }],
    [{ runs: ['Fleet dashboard 2.0'] }, { runs: ['Platform'] }, { runs: ['Nov 3'] }, { runs: [{ text: 'On track', color: '0F6CBD', b: true }] }],
    [{ runs: ['EU data residency'] }, { runs: ['Infrastructure'] }, { runs: ['Nov 21'] }, { runs: [{ text: 'At risk', color: 'C50F1F', b: true }] }],
    [{ runs: ['Partner API v3'] }, { runs: ['Platform'] }, { runs: ['Dec 9'] }, { runs: [{ text: 'On track', color: '0F6CBD', b: true }] }],
    [{ runs: ['Sensor firmware 5.2'] }, { runs: ['Embedded'] }, { runs: ['Dec 16'] }, { runs: [{ text: 'Planning', color: '605E5C', b: true }] }],
  ]

  const body = [
    para([{ text: 'Halcyon Instruments', color: '0F6CBD', b: true }], { after: 40 }),
    para(['Quarterly Business Review'], { style: 'Title' }),
    para(['Third quarter, fiscal 2026 · Prepared for the board of directors'], { style: 'Subtitle' }),
    table([2340, 2340, 2340, 2340], [[
      { runs: [{ text: 'Revenue', color: '605E5C', sz: 18 }, { text: '' }], fill: 'F3F6FA' },
      { runs: [{ text: 'Gross margin', color: '605E5C', sz: 18 }], fill: 'F3F6FA' },
      { runs: [{ text: 'Net retention', color: '605E5C', sz: 18 }], fill: 'F3F6FA' },
      { runs: [{ text: 'Customers', color: '605E5C', sz: 18 }], fill: 'F3F6FA' },
    ], [
      { runs: [{ text: '$13.6M', b: true, sz: 36, color: '0F4C81' }], fill: 'F3F6FA' },
      { runs: [{ text: '64.2%', b: true, sz: 36, color: '0F4C81' }], fill: 'F3F6FA' },
      { runs: [{ text: '118%', b: true, sz: 36, color: '0F4C81' }], fill: 'F3F6FA' },
      { runs: [{ text: '1,284', b: true, sz: 36, color: '0F4C81' }], fill: 'F3F6FA' },
    ]]),
    H1('Executive summary'),
    P('Revenue grew to ', { text: '$13.6 million', b: true }, ' in the third quarter, up 47% on the same quarter last year and ahead of plan for the second quarter running. Growth was broad: every region expanded, and Asia Pacific, our newest market, grew fastest on a percentage basis.'),
    P('Gross margin improved by 2.1 points as the field calibration kit moved to the new contract manufacturer. Operating expenses grew more slowly than revenue, and we ended the quarter with ', { text: '22 months of runway', i: true }, ' at the current burn rate.'),
    bullet({ text: 'Bookings', b: true }, ' reached $15.2M, a record, driven by three enterprise renewals in Europe.'),
    bullet({ text: 'Churn', b: true }, ' fell to 0.8% of annual recurring revenue, the lowest since launch.'),
    bullet({ text: 'Headcount', b: true }, ' closed at 212, nine below plan; hiring is concentrated in support and platform engineering.'),
    H1('Revenue by region'),
    P('All three regions grew quarter on quarter. North America remains the largest market at 45% of revenue; Europe benefited from the renewals noted above.'),
    table([2600, 1300, 1300, 1300, 1300, 1060], revenueRows, { header: true, band: 'F7F9FC' }),
    inlinePicture('rIdFig1', 5486400, 2377440, 'Figure 1'),
    para([{ text: 'Figure 1. ', b: true }, { text: 'Quarterly revenue by region, in millions of dollars (North America, Europe, Asia Pacific).', i: true, color: '605E5C' }], { align: 'center', after: 240 }),
    H1('Product milestones'),
    P('Five milestones are tracked for the fourth quarter. The EU data residency work is at risk because the second region was provisioned two weeks late; a recovery plan is described below.'),
    table([3600, 2000, 1500, 2260], milestones, { header: true, band: 'F7F9FC' }),
    H2('Recovery plan for EU data residency'),
    step('Move two platform engineers from the partner API team for six weeks.'),
    step('Run the migration rehearsal in staging on November 4 instead of November 18.'),
    step('Hold the customer announcement until the rehearsal has passed its rollback test.'),
    H1('Outlook'),
    P('We are raising the full-year revenue outlook to between $50 million and $52 million. The main risks are component lead times for the next sensor generation and the timing of two public-sector contracts that slipped from the third quarter into the fourth.'),
    H2('Priorities for the fourth quarter'),
    bullet('Ship fleet dashboard 2.0 and the partner API v3 on their current dates.'),
    bullet('Bring EU data residency back on schedule, with weekly status to the board.'),
    bullet('Close the two public-sector contracts and begin onboarding in January.'),
    bullet('Finish the support reorganisation so that every enterprise account has a named engineer.'),
    para([{ text: 'This review was prepared by the finance team. Figures are unaudited.', i: true, color: '605E5C', sz: 18 }], { before: 360 }),
  ].join('')

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const document = `${XML}<w:document ${W} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${body}` +
    `<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/><w:footerReference w:type="default" r:id="rIdFtr"/>` +
    `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1300" w:right="1440" w:bottom="1300" w:left="1440" w:header="620" w:footer="620" w:gutter="0"/></w:sectPr></w:body></w:document>`
  const header = `${XML}<w:hdr ${W}>${para([{ text: 'Halcyon Instruments  ·  Q3 2026 business review', color: '8A94A6', sz: 17 }], { align: 'right', after: 0 })}</w:hdr>`
  const footer = `${XML}<w:ftr ${W}>${para([{ text: 'Confidential  ·  Page ', color: '8A94A6', sz: 17 }, { text: '1', field: 'PAGE', color: '8A94A6', sz: 17 }, { text: ' of ', color: '8A94A6', sz: 17 }, { text: '1', field: 'NUMPAGES', color: '8A94A6', sz: 17 }], { align: 'center', after: 0 })}</w:ftr>`
  const styles = `${XML}<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:color w:val="242424"/><w:sz w:val="21"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="288" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:b/><w:color w:val="0F2B46"/><w:sz w:val="56"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="320"/></w:pPr><w:rPr><w:color w:val="605E5C"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="400" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="0F4C81"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="280" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="0F6CBD"/><w:sz w:val="25"/></w:rPr></w:style>
</w:styles>`
  const lvl = (fmt: string, text: string) => `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="540" w:hanging="300"/></w:pPr></w:lvl>`
  const numbering = `${XML}<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:abstractNum w:abstractNumId="0">${lvl('bullet', '•')}</w:abstractNum><w:abstractNum w:abstractNumId="1">${lvl('decimal', '%1.')}</w:abstractNum>` +
    `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`)
  zip.file('_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdStyles" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rIdNum" Type="${REL}/numbering" Target="numbering.xml"/>
<Relationship Id="rIdHdr" Type="${REL}/header" Target="header1.xml"/><Relationship Id="rIdFtr" Type="${REL}/footer" Target="footer1.xml"/>
<Relationship Id="rIdFig1" Type="${REL}/image" Target="media/figure1.png"/></Relationships>`)
  zip.file('word/document.xml', document)
  zip.file('word/styles.xml', styles)
  zip.file('word/numbering.xml', numbering)
  zip.file('word/header1.xml', header)
  zip.file('word/footer1.xml', footer)
  zip.file('word/media/figure1.png', revenueFigure())
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

// ---------------------------------------------------------------------------
// Excel
// ---------------------------------------------------------------------------

interface XCell { v: string | number; s?: number; f?: string }
type XRow = Array<XCell | null>

const colName = (i: number): string => (i >= 26 ? colName(Math.floor(i / 26) - 1) : '') + String.fromCharCode(65 + (i % 26))

/** Cell style indices into XLSX_STYLES' cellXfs. */
const S = { title: 1, header: 2, text: 3, money: 4, pct: 5, totalLabel: 6, totalMoney: 7, subtitle: 8, int: 9, date: 10, totalPct: 11, headerLeft: 12, dateHeader: 13 }

const XLSX_STYLES = `${XML}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="3"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/><numFmt numFmtId="165" formatCode="0.0%"/><numFmt numFmtId="166" formatCode="d mmm yyyy"/></numFmts>
<fonts count="5"><font><sz val="10"/><color rgb="FF242424"/><name val="Arial"/></font><font><b/><sz val="16"/><color rgb="FF0F2B46"/><name val="Arial"/></font>
<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FF242424"/><name val="Arial"/></font><font><i/><sz val="10"/><color rgb="FF605E5C"/><name val="Arial"/></font></fonts>
<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF0F4C81"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF6"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>
<border><left/><right/><top/><bottom style="thin"><color rgb="FFD5DCE6"/></bottom><diagonal/></border>
<border><left/><right/><top style="medium"><color rgb="FF0F4C81"/></top><bottom style="medium"><color rgb="FF0F4C81"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="14">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="0" fontId="3" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="164" fontId="3" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left"/></xf>
<xf numFmtId="165" fontId="3" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
<xf numFmtId="166" fontId="2" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
</cellXfs></styleSheet>`

type SparklineColour = { rgb: string } | { theme: number; tint?: number }
interface SampleSparklineGroup {
  attrs: Record<string, string | number>
  colours: Partial<Record<'colorSeries' | 'colorNegative' | 'colorAxis' | 'colorMarkers' | 'colorFirst' | 'colorLast' | 'colorHigh' | 'colorLow', SparklineColour>>
  sparklines: Array<{ f: string; sqref: string }>
  dateRange?: string
}
interface SheetRel { id: string; type: string; target: string }
interface SheetSpec {
  name: string; rows: XRow[]; widths: number[]; merges?: string[]; freezeRows?: number; autoFilter?: string; rowHeights?: Record<number, number>; sparklineGroups?: SampleSparklineGroup[]
  /** Raw `<conditionalFormatting>` elements, written after the merges. */
  conditionalFormatting?: string
  /** Relationships of this sheet's part (tables, pivot tables), and the table parts it lists. */
  rels?: SheetRel[]
  tableParts?: string[]
  showGridLines?: boolean
}
/** Package parts beyond the sheets: a theme, pivot caches, tables. */
interface XlsxExtras {
  styles?: string
  theme?: string
  parts?: Array<{ path: string; xml: string; contentType: string }>
  workbookRels?: SheetRel[]
  /** Written after `<definedNames>` (for example `<pivotCaches>`). */
  workbookTail?: string
}

const SPARKLINE_EXTENSION_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}'
const SPARKLINE_X14_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const SPARKLINE_XM_NS = 'http://schemas.microsoft.com/office/excel/2006/main'
const SPARKLINE_X14AC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac'

/** Extension structure and child order match the Excel-captured reference workbooks. */
function sparklineExtLst(groups: SampleSparklineGroup[] | undefined): string {
  if (!groups?.length) return ''
  const colourOrder = ['colorSeries', 'colorNegative', 'colorAxis', 'colorMarkers', 'colorFirst', 'colorLast', 'colorHigh', 'colorLow'] as const
  const groupXml = groups.map((group) => {
    const attrs = Object.entries(group.attrs).map(([key, value]) => ` ${key}="${esc(String(value))}"`).join('')
    const colours = colourOrder.flatMap((key) => {
      const colour = group.colours[key]
      if (!colour) return []
      const value = 'rgb' in colour
        ? `rgb="${colour.rgb}"`
        : `theme="${colour.theme}"${colour.tint === undefined ? '' : ` tint="${colour.tint}"`}`
      return [`<x14:${key} ${value}/>`]
    }).join('')
    const dateRange = group.dateRange ? `<xm:f>${esc(group.dateRange)}</xm:f>` : ''
    const sparklines = group.sparklines.map((sparkline) => `<x14:sparkline><xm:f>${esc(sparkline.f)}</xm:f><xm:sqref>${esc(sparkline.sqref)}</xm:sqref></x14:sparkline>`).join('')
    return `<x14:sparklineGroup${attrs}>${colours}${dateRange}<x14:sparklines>${sparklines}</x14:sparklines></x14:sparklineGroup>`
  }).join('')
  return `<extLst><ext uri="${SPARKLINE_EXTENSION_URI}" xmlns:x14="${SPARKLINE_X14_NS}"><x14:sparklineGroups xmlns:xm="${SPARKLINE_XM_NS}">${groupXml}</x14:sparklineGroups></ext></extLst>`
}

async function writeXlsx(sheets: SheetSpec[], extras: XlsxExtras = {}): Promise<Uint8Array> {
  const strings: string[] = []
  const stringIndex = new Map<string, number>()
  const sst = (s: string) => {
    let i = stringIndex.get(s)
    if (i === undefined) { i = strings.length; strings.push(s); stringIndex.set(s, i) }
    return i
  }
  const sheetXml = (sheet: SheetSpec) => {
    const rows = sheet.rows.map((row, ri) => {
      const ht = sheet.rowHeights?.[ri + 1]
      const cells = row.map((c, ci) => {
        if (!c) return ''
        const ref = `${colName(ci)}${ri + 1}`
        const s = c.s !== undefined ? ` s="${c.s}"` : ''
        const f = c.f ? `<f>${esc(c.f)}</f>` : ''
        return typeof c.v === 'string' && !c.f ? `<c r="${ref}"${s} t="s"><v>${sst(c.v)}</v></c>` : `<c r="${ref}"${s}>${f}<v>${c.v}</v></c>`
      }).join('')
      return `<row r="${ri + 1}"${ht ? ` ht="${ht}" customHeight="1"` : ''}>${cells}</row>`
    }).join('')
    const pane = sheet.freezeRows ? `<pane ySplit="${sheet.freezeRows}" topLeftCell="A${sheet.freezeRows + 1}" activePane="bottomLeft" state="frozen"/>` : ''
    const sparkline = Boolean(sheet.sparklineGroups?.length)
    const namespaces = sparkline
      ? ` xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac" xmlns:x14ac="${SPARKLINE_X14AC_NS}"`
      : ''
    return `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"${namespaces}>` +
      `<sheetViews><sheetView workbookViewId="0" showGridLines="${sheet.showGridLines === false ? 0 : 1}">${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>` +
      `<cols>${sheet.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>` +
      `<sheetData>${rows}</sheetData>${sheet.autoFilter ? `<autoFilter ref="${sheet.autoFilter}"/>` : ''}` +
      `${sheet.merges?.length ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''}` +
      `${sheet.conditionalFormatting ?? ''}` +
      `<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>` +
      `${sheet.tableParts?.length ? `<tableParts count="${sheet.tableParts.length}">${sheet.tableParts.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts>` : ''}${sparklineExtLst(sheet.sparklineGroups)}</worksheet>`
  }
  const sheetParts = sheets.map(sheetXml)
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    (extras.parts ?? []).filter((part) => part.contentType).map((part) => `<Override PartName="/${part.path}" ContentType="${part.contentType}"/>`).join('') +
    (extras.theme ? '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' : '') +
    `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`)
  zip.file('_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  zip.file('xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets>${sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>` +
    `${sheets.some((s) => s.autoFilter) ? `<definedNames>${sheets.map((s, i) => (s.autoFilter ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${esc(s.name)}'!$${s.autoFilter.replace(':', ':$').replace(/([A-Z]+)(\d+)/g, '$1$$$2')}</definedName>` : '')).join('')}</definedNames>` : ''}${extras.workbookTail ?? ''}</workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    (extras.workbookRels ?? []).map((rel) => `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${rel.target}"/>`).join('') +
    (extras.theme ? `<Relationship Id="rIdTheme" Type="${REL}/theme" Target="theme/theme1.xml"/>` : '') +
    `<Relationship Id="rIdSst" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rIdStyles" Type="${REL}/styles" Target="styles.xml"/></Relationships>`)
  sheetParts.forEach((xml, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, xml))
  sheets.forEach((sheet, i) => {
    if (sheet.rels?.length) zip.file(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheet.rels.map((rel) => `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${rel.target}"/>`).join('')}</Relationships>`)
  })
  for (const part of extras.parts ?? []) zip.file(part.path, part.xml)
  if (extras.theme) zip.file('xl/theme/theme1.xml', extras.theme)
  zip.file('xl/sharedStrings.xml', `${XML}<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')}</sst>`)
  zip.file('xl/styles.xml', extras.styles ?? XLSX_STYLES)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

/** A small, presentation-quality budget workbook: two sheets, formulas with cached values. */
async function budgetXlsx(): Promise<Uint8Array> {
  const lines: Array<[string, number[]]> = [
    ['Salaries and benefits', [1_820_000, 1_870_000, 1_940_000, 2_010_000]],
    ['Cloud infrastructure', [212_000, 228_000, 241_000, 259_000]],
    ['Contract manufacturing', [640_000, 702_000, 755_000, 790_000]],
    ['Marketing programs', [180_000, 240_000, 215_000, 300_000]],
    ['Travel and events', [64_000, 92_000, 71_000, 110_000]],
    ['Facilities', [118_000, 118_000, 121_000, 121_000]],
    ['Software and tools', [46_000, 48_000, 52_000, 55_000]],
    ['Professional services', [72_000, 38_000, 44_000, 90_000]],
  ]
  const first = 5
  const totals = [0, 1, 2, 3].map((q) => lines.reduce((s, [, v]) => s + v[q], 0))
  const grand = totals.reduce((a, b) => a + b, 0)
  const budgetRows: XRow[] = [
    [{ v: 'Operating budget, fiscal 2027', s: S.title }],
    [{ v: 'Halcyon Instruments · all figures in US dollars', s: S.subtitle }],
    [],
    [{ v: 'Cost line', s: S.headerLeft }, ...['Q1', 'Q2', 'Q3', 'Q4', 'Full year', 'Share'].map((v) => ({ v, s: S.header }))],
    ...lines.map(([name, v], i): XRow => {
      const r = first + i
      const total = v.reduce((a, b) => a + b, 0)
      return [{ v: name, s: S.text }, ...v.map((n) => ({ v: n, s: S.money })), { v: total, s: S.money, f: `SUM(B${r}:E${r})` }, { v: total / grand, s: S.pct, f: `F${r}/$F$${first + lines.length}` }]
    }),
    [{ v: 'Total', s: S.totalLabel }, ...totals.map((n, q) => ({ v: n, s: S.totalMoney, f: `SUM(${colName(q + 1)}${first}:${colName(q + 1)}${first + lines.length - 1})` })),
      { v: grand, s: S.totalMoney, f: `SUM(F${first}:F${first + lines.length - 1})` }, { v: 1, s: S.totalPct, f: `SUM(G${first}:G${first + lines.length - 1})` }],
  ]

  const people: Array<[string, number, number, number]> = [
    ['Engineering', 96, 104, 118], ['Hardware', 28, 31, 33], ['Support', 22, 30, 36], ['Sales', 31, 34, 40], ['Marketing', 12, 13, 15], ['Operations', 14, 15, 16], ['Finance and legal', 9, 9, 10],
  ]
  const hcRows: XRow[] = [
    [{ v: 'Headcount plan', s: S.title }],
    [{ v: 'End-of-period employees by team', s: S.subtitle }],
    [],
    [{ v: 'Team', s: S.headerLeft }, ...['Today', 'Mid-year', 'Year end', 'Growth'].map((v) => ({ v, s: S.header }))],
    ...people.map(([team, a, b, c], i): XRow => [{ v: team, s: S.text }, { v: a, s: S.int }, { v: b, s: S.int }, { v: c, s: S.int }, { v: (c - a) / a, s: S.pct, f: `D${first + i}/B${first + i}-1` }]),
    [{ v: 'Total', s: S.totalLabel }, ...[1, 2, 3].map((k) => ({ v: people.reduce((s, p) => s + (p[k] as number), 0), s: S.totalLabel, f: `SUM(${colName(k)}${first}:${colName(k)}${first + people.length - 1})` })),
      { v: people.reduce((s, p) => s + p[3], 0) / people.reduce((s, p) => s + p[1], 0) - 1, s: S.totalPct, f: `D${first + people.length}/B${first + people.length}-1` }],
  ]
  return writeXlsx([
    { name: 'Budget', rows: budgetRows, widths: [28, 13, 13, 13, 13, 14, 9], merges: ['A1:G1', 'A2:G2'], freezeRows: 4, rowHeights: { 1: 26, 4: 20 } },
    { name: 'Headcount', rows: hcRows, widths: [24, 12, 12, 12, 10], merges: ['A1:E1', 'A2:E2'], freezeRows: 4, rowHeights: { 1: 26, 4: 20 } },
  ])
}

/** A 2,500-row sales ledger for the interactive spreadsheet demo (sort, filter, find, freeze panes). */
async function ledgerXlsx(): Promise<Uint8Array> {
  let seed = 20261024
  const rand = () => ((seed = (seed * 1103515245 + 12345) % 2 ** 31) / 2 ** 31)
  const pick = <T,>(xs: T[]) => xs[Math.floor(rand() * xs.length)]
  const regions = ['North America', 'Europe', 'Asia Pacific', 'Latin America']
  const reps = ['A. Okafor', 'B. Lindqvist', 'C. Tanaka', 'D. Moreau', 'E. Novak', 'F. Haddad', 'G. Silva', 'H. Kim', 'I. Rossi', 'J. Patel']
  const products = [['Field calibration kit', 4800], ['Sensor array S5', 1250], ['Fleet dashboard (seat)', 420], ['Gateway G2', 2100], ['Support plan', 3600], ['Partner API (annual)', 9800]] as const
  const statuses = ['Closed', 'Closed', 'Closed', 'Invoiced', 'Pending']
  const day0 = 46023 // 1 Jan 2026 as an Excel serial date
  const rows: XRow[] = [[...['Order', 'Date', 'Region', 'Sales rep', 'Product', 'Units', 'Unit price', 'Amount', 'Status'].map((v, i) => ({ v, s: i < 5 || i === 8 ? S.headerLeft : S.header }))]]
  for (let i = 0; i < 2500; i++) {
    const [product, price] = pick([...products])
    const units = 1 + Math.floor(rand() * (price > 4000 ? 6 : 40))
    const r = i + 2
    rows.push([
      { v: `HI-${String(26000 + i)}`, s: S.text },
      { v: day0 + Math.floor((i / 2500) * 296), s: S.date },
      { v: pick(regions), s: S.text },
      { v: pick(reps), s: S.text },
      { v: product, s: S.text },
      { v: units, s: S.int },
      { v: price, s: S.money },
      { v: units * price, s: S.money, f: `F${r}*G${r}` },
      { v: pick(statuses), s: S.text },
    ])
  }
  return writeXlsx([{ name: 'Orders', rows, widths: [12, 13, 15, 14, 24, 8, 11, 12, 10], freezeRows: 1, autoFilter: `A1:I${rows.length}`, rowHeights: { 1: 20 } }])
}

/** A compact KPI dashboard demonstrating Excel sparklines in a worksheet. */
async function sparklineDashboardXlsx(): Promise<Uint8Array> {
  const excelDate = (iso: string) => Math.round((Date.parse(`${iso}T00:00:00Z`) - Date.UTC(1899, 11, 30)) / 86_400_000)
  const periods = ['2026-01-01', '2026-01-31', '2026-02-28', '2026-03-31', '2026-05-31', '2026-08-31', '2026-10-31', '2026-12-31']
  const values = (label: string, numbers: number[], style = S.int): XRow => [
    { v: label, s: S.text },
    ...numbers.map((v) => ({ v, s: style })),
    null, // J is the sparkline host cell.
  ]
  const rowSpark = (row: number) => ({ f: `Dashboard!B${row}:I${row}`, sqref: `J${row}` })
  const series = 'FF0F6CBD'
  const positive = 'FF107C41'
  const negative = 'FFC50F1F'
  const rows: XRow[] = [
    [{ v: 'Halcyon Instruments · KPI dashboard', s: S.title }],
    [{ v: 'Irregular checkpoints · revenue and operating trends · values in USD thousands', s: S.subtitle }],
    [],
    [{ v: 'Metric / date', s: S.headerLeft }, ...periods.map((d) => ({ v: excelDate(d), s: S.dateHeader })), { v: 'Trend', s: S.header }],
    values('North America sales ($k)', [1240, 1320, 1280, 1510, 1630, 1580, 1790, 1940]),
    values('Europe sales ($k)', [840, 910, 895, 1020, 1100, 1080, 1210, 1300]),
    values('Asia Pacific sales ($k)', [420, 510, 490, 640, 710, 735, 880, 1020]),
    values('Net bookings ($k)', [120, -45, 85, 160, -20, 110, 175, 90]),
    values('Plan met', [1, 1, -1, 1, -1, 1, 1, 1]),
    values('Customer retention', [0.91, 0.92, 0.915, 0.94, 0.955, 0.948, 0.97, 0.982], S.pct),
  ]
  return writeXlsx([{
    name: 'Dashboard', rows, widths: [25, 12, 12, 12, 12, 12, 12, 12, 12, 28], merges: ['A1:J1', 'A2:J2'], freezeRows: 4, rowHeights: { 1: 26, 2: 20, 4: 24, 5: 30, 6: 30, 7: 30, 8: 30, 9: 30, 10: 30 },
    sparklineGroups: [
      {
        attrs: { type: 'line', displayEmptyCellsAs: 'gap', markers: 1, high: 1, low: 1, minAxisType: 'group', maxAxisType: 'group' },
        colours: { colorSeries: { rgb: series }, colorMarkers: { rgb: series }, colorHigh: { rgb: positive }, colorLow: { rgb: negative } },
        sparklines: [rowSpark(5), rowSpark(6), rowSpark(7)],
      },
      {
        attrs: { type: 'column', displayEmptyCellsAs: 'zero', negative: 1 },
        colours: { colorSeries: { rgb: series }, colorNegative: { rgb: negative } },
        sparklines: [rowSpark(8)],
      },
      {
        attrs: { type: 'stacked', negative: 1 },
        colours: { colorSeries: { rgb: series }, colorNegative: { rgb: negative } },
        sparklines: [rowSpark(9)],
      },
      {
        attrs: { type: 'line', displayEmptyCellsAs: 'gap', dateAxis: 1, markers: 1 },
        colours: { colorSeries: { rgb: series }, colorMarkers: { rgb: series } },
        dateRange: 'Dashboard!B4:I4',
        sparklines: [rowSpark(10)],
      },
    ],
  }])
}

// ---------------------------------------------------------------------------
// PowerPoint: a deck that exercises the slideshow
// ---------------------------------------------------------------------------

const EMU = 12700 // per point
const pt = (n: number) => String(Math.round(n * EMU))

/** Strip the builder's default black outline from every shape (it is a test-fixture default). */
async function noOutlines(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async('string')
    zip.file(name, xml
      .replace(/<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"\/><\/a:solidFill><\/a:ln>/g, '<a:ln><a:noFill/></a:ln>')
      // Text boxes: no fill unless one was asked for, and generous insets.
      .replace(/<p:txBody><a:bodyPr\/>/g, '<p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="ctr"/>'))
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

/** One click: fade the shape in (presetID 10, Fade entrance). */
function fadeIn(base: number, spid: number): string {
  return `<p:par><p:cTn id="${base}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>` +
    `<p:par><p:cTn id="${base + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
    `<p:par><p:cTn id="${base + 2}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
    `<p:set><p:cBhvr><p:cTn id="${base + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>` +
    `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${base + 4}" dur="500"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:animEffect>` +
    `</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`
}

const p14 = (xml: string, fallback = '<p:transition spd="slow"><p:fade/></p:transition>') => ({ xml, wrapInAlternateContent: { requires: 'p14', fallbackXml: fallback } })

async function launchPptx(): Promise<Uint8Array> {
  const W = 12192000, H = 6858000
  const text = (id: number, x: number, y: number, w: number, h: number, paragraphs: PptxShapeSpec['paragraphs'], fill?: string, name?: string, prst = 'rect'): PptxShapeSpec =>
    ({ id, name, prst, off: [pt(x), pt(y)], ext: [pt(w), pt(h)], fill, paragraphs })
  const title = (id: number, s: string, color = '0F2B46') => text(id, 48, 40, 864, 70, [{ align: 'l', runs: [{ text: s, b: true, sz: '3600', color }] }])
  const card = (id: number, x: number, heading: string, body: string, accent: string): PptxShapeSpec =>
    text(id, x, 150, 268, 200, [
      { align: 'l', runs: [{ text: heading, b: true, sz: '2200', color: accent }] },
      { align: 'l', runs: [{ text: body, sz: '1600', color: '3B3A39' }] },
    ], 'F3F6FA')

  const slides: PptxSlideSpec[] = [
    {
      layout: [0, 0],
      shapes: [
        text(2, 64, 170, 832, 90, [{ align: 'l', runs: [{ text: 'Introducing Fleet Dashboard 2.0', b: true, sz: '4800', color: 'FFFFFF' }] }]),
        text(3, 64, 262, 832, 50, [{ align: 'l', runs: [{ text: 'Every sensor, every site, one view. Launch plan for Q4 2026.', sz: '2200', color: 'C7E0F4' }] }]),
        text(4, 64, 470, 600, 30, [{ align: 'l', runs: [{ text: 'Halcyon Instruments  ·  Product marketing', sz: '1400', color: '9FC5E8' }] }]),
      ],
      notes: [['Welcome everyone. This deck shows the officeview slideshow: transitions, click builds, Morph and speaker notes.'], ['Press N or the right arrow to advance.']],
    },
    {
      layout: [0, 1],
      transition: { xml: '<p:transition spd="slow"><p:push dir="u"/></p:transition>' },
      shapes: [
        title(2, 'Why customers are asking for it'),
        card(3, 48, 'Too many tabs', 'Operators watch an average of 6 tools to follow one fleet. Alerts arrive late or twice.', '0F6CBD'),
        card(4, 346, 'Slow answers', 'A question like "which gateways dropped out overnight?" takes a support ticket today.', 'C50F1F'),
        card(5, 644, 'One view', 'Dashboard 2.0 puts live status, history and alerts on one screen, on any device.', '107C41'),
      ],
      timingXml: timingXmlOf(mainSeqXml([fadeIn(3, 3), fadeIn(8, 4), fadeIn(13, 5)])),
      notes: [['Each card fades in on a click. These are click builds from the slide timing.']],
    },
    {
      layout: [0, 1],
      transition: p14('<p:transition spd="slow" p14:dur="1600"><p14:vortex dir="r"/></p:transition>'),
      shapes: [
        title(2, 'Launch timeline'),
        {
          id: 3, off: [pt(48), pt(140)], ext: [pt(864), pt(260)],
          table: {
            colWidths: [pt(330), pt(178), pt(178), pt(178)],
            firstRow: true, bandRow: true, styleId: 'LaunchTable',
            rows: [
              { h: pt(44), cells: ['Workstream', 'October', 'November', 'December'].map((t) => ({ paragraphs: [{ align: 'l', runs: [{ text: t, b: true, sz: '1600', color: 'FFFFFF' }] }] })) },
              ...[['Private beta, 40 customers', 'Running', 'Feedback', '—'], ['Pricing and packaging', 'Approved', '—', '—'], ['Docs and training', 'Drafting', 'Review', 'Published'], ['General availability', '—', '—', 'Dec 9']]
                .map((row) => ({ h: pt(48), cells: row.map((t, i) => ({ paragraphs: [{ align: 'l', runs: [{ text: t, b: i === 0, sz: '1500', color: '242424' }] }] })) })),
            ],
          },
        },
      ],
      notes: [['This slide arrived with the Vortex 3-D transition, drawn as a WebGL2 shader.']],
    },
    {
      layout: [0, 1],
      transition: p14('<p:transition spd="slow" p14:dur="1400"><p14:prism isContent="1"/></p:transition>'),
      shapes: [
        title(2, 'Three layers, one model'),
        text(3, 70, 190, 150, 150, [{ align: 'ctr', runs: [{ text: 'Sensors', b: true, sz: '1800', color: 'FFFFFF' }] }], '0F4C81', '!!sensors', 'ellipse'),
        text(4, 250, 190, 150, 150, [{ align: 'ctr', runs: [{ text: 'Gateways', b: true, sz: '1800', color: 'FFFFFF' }] }], '2E86C1', '!!gateways', 'ellipse'),
        text(5, 430, 190, 150, 150, [{ align: 'ctr', runs: [{ text: 'Cloud', b: true, sz: '1800', color: '0F2B46' }] }], '85C1E9', '!!cloud', 'ellipse'),
        text(6, 620, 170, 300, 200, [{ align: 'l', runs: [{ text: 'Data flows from the edge to the cloud in under two seconds.', sz: '1800', color: '3B3A39' }] }], undefined, '!!caption'),
      ],
      notes: [['Next slide uses Morph: the three circles keep their names and move into a stack.']],
    },
    {
      layout: [0, 1],
      transition: { xml: '<p:transition spd="slow"><p159:morph xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" option="byObject"/></p:transition>', wrapInAlternateContent: { requires: 'p159', fallbackXml: '<p:transition spd="slow"><p:fade/></p:transition>' } },
      shapes: [
        title(2, 'Three layers, one model'),
        text(3, 600, 110, 300, 90, [{ align: 'ctr', runs: [{ text: 'Sensors', b: true, sz: '2000', color: 'FFFFFF' }] }], '0F4C81', '!!sensors', 'roundRect'),
        text(4, 600, 220, 300, 90, [{ align: 'ctr', runs: [{ text: 'Gateways', b: true, sz: '2000', color: 'FFFFFF' }] }], '2E86C1', '!!gateways', 'roundRect'),
        text(5, 600, 330, 300, 90, [{ align: 'ctr', runs: [{ text: 'Cloud', b: true, sz: '2000', color: '0F2B46' }] }], '85C1E9', '!!cloud', 'roundRect'),
        text(6, 60, 170, 480, 200, [{ align: 'l', runs: [{ text: 'Morph moved, resized and reshaped the shapes the two slides share, matched by their !! names.', sz: '2000', color: '3B3A39' }] }], undefined, '!!caption'),
      ],
      notes: [['Morph matches shapes named with a !! prefix and animates position, size and colour.']],
    },
    {
      layout: [0, 0],
      transition: { xml: '<p:transition spd="slow"><p15:prstTrans prst="curtains"/></p:transition>', wrapInAlternateContent: { requires: 'p15', fallbackXml: '<p:transition spd="slow"><p:fade/></p:transition>' } },
      shapes: [
        text(2, 64, 190, 832, 90, [{ align: 'l', runs: [{ text: 'Thank you', b: true, sz: '5400', color: 'FFFFFF' }] }]),
        text(3, 64, 285, 832, 50, [{ align: 'l', runs: [{ text: 'Questions: launch@halcyon.example', sz: '2200', color: 'C7E0F4' }] }]),
      ],
      notes: [['Closing slide, reached with the Curtains transition. Press Esc to leave the show.']],
    },
  ]
  const bytes = await buildPptxDeck({
    slideSize: [W, H],
    masters: [{
      bg: { solid: 'FFFFFF' },
      layouts: [
        { bg: { gradient: { angle: 135, stops: [[0, '0F2B46'], [100000, '0F6CBD']] } }, showMasterSp: false },
        { bg: { solid: 'FFFFFF' }, shapes: [{ prst: 'rect', off: ['0', '0'], ext: [String(W), pt(10)], fill: '0F6CBD' }, { prst: 'rect', off: [pt(48), pt(510)], ext: [pt(864), '12700'], fill: 'E1DFDD' }] },
      ],
    }],
    slides,
  })
  return noOutlines(bytes)
}

// ---------------------------------------------------------------------------
// Writer (.odt) and RTF
// ---------------------------------------------------------------------------

async function notesOdt(): Promise<Uint8Array> {
  return buildOdt({
    extraAutoStyles: odfBulletListStyle('Bullets'),
    extraCommonStyles: odfWriterHeadingStyles() +
      '<style:style style:name="Heading_20_2" style:display-name="Heading 2" style:family="paragraph" style:parent-style-name="Heading" style:default-outline-level="2">' +
      '<style:text-properties fo:font-size="115%" fo:font-weight="bold" fo:color="#0F4C81"/></style:style>',
    pageLayouts: { pm1: { widthCm: 21, heightCm: 29.7, marginCm: 2.2 } },
    masters: {
      Standard: {
        layout: 'pm1',
        footer: [{ align: 'center', runs: [{ text: 'Design review notes · page ', color: '8A94A6', sizePt: 9 }, { text: '1', field: 'PAGE', color: '8A94A6', sizePt: 9 }] }],
      },
    },
    paras: [
      { text: 'Design review: gateway G3 enclosure', heading: 1, style: 'Heading_20_1' },
      { runs: [{ text: 'Date: ', bold: true }, { text: '21 October 2026    ' }, { text: 'Attendees: ', bold: true }, { text: 'hardware, manufacturing, support' }], spacingAfterPt: 10 },
      { text: 'Decisions', heading: 2, style: 'Heading_20_2' },
      { runs: [{ text: 'The team agreed to move from a two-part clamshell to a ' }, { text: 'single extruded body', bold: true }, { text: ' with end caps. Tooling cost goes up, but assembly time drops by about a third and the seal is easier to test.' }], spacingAfterPt: 8 },
      { runs: [{ text: 'This file is an OpenDocument Text document (', italic: true }, { text: '.odt', italic: true, bold: true }, { text: '), rendered by the same layout engine as Word files.', italic: true }], spacingAfterPt: 8 },
      { text: 'Open questions', heading: 2, style: 'Heading_20_2' },
    ],
    lists: [{ styleName: 'Bullets', items: [{ text: 'Can the supplier hold ±0.1 mm on the extrusion wall?' }, { text: 'Do we need a second gasket for the IP67 rating?' }, { text: 'Which colour does marketing want for the end caps?' }] }],
    tables: [{
      colWidths: ['7cm', '5cm', '4.6cm'],
      cellBorders: 'fo:border="0.5pt solid #C9D1DC"',
      headerRows: [{ cells: [{ text: 'Action', fill: 'E8EEF6' }, { text: 'Owner', fill: 'E8EEF6' }, { text: 'Due', fill: 'E8EEF6' }] }],
      rows: [
        { cells: [{ text: 'Request extrusion samples' }, { text: 'Manufacturing' }, { text: '4 November' }] },
        { cells: [{ text: 'Run thermal simulation' }, { text: 'Hardware' }, { text: '11 November' }] },
        { cells: [{ text: 'Update field service guide' }, { text: 'Support' }, { text: '2 December' }] },
      ],
    }],
  })
}

function letterRtf(): Uint8Array {
  const hex = Array.from(logoMark()).map((b) => b.toString(16).padStart(2, '0')).join('').replace(/(.{96})/g, '$1\n')
  const rtf = [
    '{\\rtf1\\ansi\\ansicpg1252\\deff0',
    '{\\fonttbl{\\f0\\fswiss\\fcharset0 Arial;}{\\f1\\froman\\fcharset0 Georgia;}}',
    '{\\colortbl ;\\red15\\green76\\blue129;\\red96\\green94\\blue92;\\red232\\green238\\blue246;\\red16\\green124\\blue65;}',
    '\\paperw12240\\paperh15840\\margl1440\\margr1440\\margt1200\\margb1200',
    `\\pard\\sa120{\\pict\\pngblip\\picw96\\pich96\\picwgoal720\\pichgoal720\n${hex}}\\par`,
    '\\pard\\sa0\\b\\fs28\\cf1 Halcyon Instruments\\b0\\cf0\\fs20\\par',
    '\\pard\\sa360\\cf2 400 Harbor Way, Suite 12  \\u183 ?  Portland, OR 97209\\cf0\\par',
    '\\pard\\sa240\\fs21 24 October 2026\\par',
    '\\pard\\sa240 Dear customer,\\par',
    '\\pard\\sa200\\sl300\\slmult1 Thank you for joining the private beta of \\b Fleet Dashboard 2.0\\b0 . This letter is a Rich Text Format (\\i .rtf\\i0 ) file, parsed straight from its byte stream and laid out by the same engine that renders Word documents.\\par',
    '\\pard\\sa200\\sl300\\slmult1 Your beta account includes the following:\\par',
    '\\trowd\\trgaph108\\trleft0',
    '\\clcbpat3\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx4680',
    '\\clcbpat3\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx9360',
    '\\intbl\\b Item\\b0\\cell\\intbl\\b Included\\b0\\cell\\row',
    '\\trowd\\trgaph108\\trleft0',
    '\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx4680',
    '\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx9360',
    '\\intbl Dashboard seats\\cell\\intbl 25\\cell\\row',
    '\\trowd\\trgaph108\\trleft0',
    '\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx4680',
    '\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx9360',
    '\\intbl Data retention\\cell\\intbl 13 months\\cell\\row',
    '\\trowd\\trgaph108\\trleft0',
    '\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx4680',
    '\\clbrdrt\\brdrs\\brdrcf2\\clbrdrl\\brdrs\\brdrcf2\\clbrdrb\\brdrs\\brdrcf2\\clbrdrr\\brdrs\\brdrcf2\\cellx9360',
    '\\intbl Support\\cell\\intbl \\cf4\\b Named engineer\\b0\\cf0\\cell\\row',
    '\\pard\\sa200\\sb240\\sl300\\slmult1 We will send a short survey at the end of each month. If anything breaks, reply to this letter or write to beta@halcyon.example.\\par',
    '\\pard\\sa0 Kind regards,\\par',
    '\\pard\\sa0\\sb360\\b Mara Ellison\\b0\\par',
    '\\pard\\cf2 Head of Product, Halcyon Instruments\\cf0\\par',
    '}',
  ].join('\n')
  return new TextEncoder().encode(rtf)
}

// ---------------------------------------------------------------------------
// Excel conditional formatting, tables and pivot tables (Calibri 11, Office theme)
// ---------------------------------------------------------------------------

const SML = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SML_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

/** Cell style indices into CALIBRI_STYLES' cellXfs. */
const C = { title: 1, header: 2, money: 3, pct: 4, int: 5, dec: 6, note: 7 }

/** Calibri 11, the font Excel's own conditional-formatting captures were measured in. dxf 0 is Excel's light red fill,
 * dxf 1 its green fill. They set no font: a rule that changes fonts moves the row's text, and the viewer then withholds
 * the row's icons, whose placement was measured only on rows of plain Calibri 11. */
const CALIBRI_STYLES = `${XML}<styleSheet xmlns="${SML}">
<numFmts count="2"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/><numFmt numFmtId="165" formatCode="0.0"/></numFmts>
<fonts count="4"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="14"/><color rgb="FF0F2B46"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><i/><sz val="11"/><color rgb="FF605E5C"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="8">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="2"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
<dxf><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf></dxfs>
<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>`

/** The Office 2013–2022 colour and font scheme, which the built-in table and pivot styles are drawn from. */
const OFFICE_THEME = `${XML}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>
<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>
<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>
<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
</a:themeElements></a:theme>`

/**
 * A store scorecard with the five conditional-formatting kinds the viewer draws: a data bar, a three-colour scale,
 * an icon set, a "greater than" highlight and a top-3 rule. Rows are Calibri 11 at the default 15 pt height, the
 * geometry Excel's icon captures were measured on.
 */
async function scorecardXlsx(): Promise<Uint8Array> {
  const stores: Array<[string, string, number, number, number, number, number]> = [
    // store, region, sales, vs target, satisfaction (1–5), returns, growth
    ['Harbour Point', 'East', 412000, 1.12, 4.6, 0.021, 0.14],
    ['Mill Street', 'East', 286000, 0.93, 3.9, 0.048, 0.03],
    ['Riverside', 'East', 198000, 0.81, 3.1, 0.071, -0.06],
    ['Northgate', 'North', 355000, 1.04, 4.2, 0.033, 0.09],
    ['Pine Ridge', 'North', 241000, 0.88, 3.6, 0.055, 0.01],
    ['Lakeshore', 'North', 307000, 0.99, 4.0, 0.029, 0.05],
    ['Old Town', 'South', 468000, 1.21, 4.8, 0.018, 0.18],
    ['Cedar Park', 'South', 173000, 0.76, 2.8, 0.083, -0.09],
    ['Bayview', 'South', 329000, 1.01, 4.1, 0.037, 0.07],
    ['Westfield', 'West', 389000, 1.08, 4.4, 0.026, 0.11],
    ['Canyon Road', 'West', 222000, 0.85, 3.4, 0.062, -0.02],
    ['Summit', 'West', 264000, 0.91, 3.8, 0.044, 0.02],
  ]
  const first = 4, last = first + stores.length - 1
  const rows: XRow[] = [
    [{ v: 'Store scorecard, Q3 2026', s: C.title }],
    [{ v: 'Halcyon Retail. Conditional formatting: data bars, a colour scale, icon sets and highlight rules.', s: C.note }],
    ['Store', 'Region', 'Sales', 'vs target', 'Satisfaction', 'Returns', 'Growth'].map((v) => ({ v, s: C.header })),
    ...stores.map(([store, region, sales, target, sat, returns, growth]) => [
      { v: store }, { v: region }, { v: sales, s: C.money }, { v: target, s: C.pct }, { v: sat, s: C.dec }, { v: returns, s: C.pct }, { v: growth, s: C.pct },
    ]),
  ]
  const range = (col: string) => `${col}${first}:${col}${last}`
  const cf = [
    `<conditionalFormatting sqref="${range('C')}"><cfRule type="dataBar" priority="5"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>`,
    `<conditionalFormatting sqref="${range('D')}"><cfRule type="colorScale" priority="4"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>`,
    `<conditionalFormatting sqref="${range('E')}"><cfRule type="iconSet" priority="3"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>`,
    `<conditionalFormatting sqref="${range('F')}"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>0.05</formula></cfRule></conditionalFormatting>`,
    `<conditionalFormatting sqref="${range('G')}"><cfRule type="top10" dxfId="1" priority="1" rank="3"/></conditionalFormatting>`,
  ].join('')
  return writeXlsx([{ name: 'Scorecard', rows, widths: [16, 10, 13, 11, 13, 10, 10], conditionalFormatting: cf }], { styles: CALIBRI_STYLES, theme: OFFICE_THEME })
}

/**
 * An Excel table in a built-in table style, and a pivot table over it. The pivot's saved cells are the sums of the
 * table's rows in Excel's compact layout, so the interactive viewer can recompute it: expand and collapse regions,
 * filter, sort, or rearrange it in the field list.
 */
async function pivotXlsx(): Promise<Uint8Array> {
  const regions = ['East', 'North', 'South', 'West']
  const products = ['Gadgets', 'Tools', 'Widgets']
  const price = [24, 15, 9]
  const orders = Array.from({ length: 24 }, (_, i) => {
    const region = i % 4, product = Math.floor(i / 4) % 3, units = 5 + ((i * 7) % 23)
    return { id: 1001 + i, region, product, units, sales: units * price[product] }
  })
  const last = orders.length + 1

  // Orders: the source table.
  const orderRows: XRow[] = [
    ['Order', 'Region', 'Product', 'Units', 'Sales'].map((v) => ({ v })),
    ...orders.map((o) => [{ v: o.id }, { v: regions[o.region] }, { v: products[o.product] }, { v: o.units, s: C.int }, { v: o.sales, s: C.money }]),
  ]
  const tableXml = `${XML}<table xmlns="${SML}" id="1" name="Orders" displayName="Orders" ref="A1:E${last}" totalsRowShown="0">` +
    `<autoFilter ref="A1:E${last}"/><tableColumns count="5">${['Order', 'Region', 'Product', 'Units', 'Sales'].map((n, i) => `<tableColumn id="${i + 1}" name="${n}"/>`).join('')}</tableColumns>` +
    '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'

  // Summary: Sum of Sales by Region, then Product, in compact form (subtotals at the top of each region).
  const sum = (pred: (o: typeof orders[number]) => boolean) => orders.filter(pred).reduce((t, o) => t + o.sales, 0)
  const summaryRows: XRow[] = [
    [{ v: 'Sales by region and product', s: C.title }],
    [{ v: 'A pivot table over the Orders table. Open it with interactive sheets to change it.', s: C.note }],
    [{ v: 'Row Labels' }, { v: 'Sum of Sales' }],
  ]
  const rowItems: string[] = []
  regions.forEach((region, r) => {
    summaryRows.push([{ v: region }, { v: sum((o) => o.region === r), s: C.money }])
    rowItems.push(`<i>${r ? `<x v="${r}"/>` : '<x/>'}</i>`)
    products.forEach((product, p) => {
      summaryRows.push([{ v: product }, { v: sum((o) => o.region === r && o.product === p), s: C.money }])
      rowItems.push(`<i r="1">${p ? `<x v="${p}"/>` : '<x/>'}</i>`)
    })
  })
  summaryRows.push([{ v: 'Grand Total' }, { v: sum(() => true), s: C.money }])
  rowItems.push('<i t="grand"><x/></i>')
  const pivotEnd = summaryRows.length

  const items = (n: number) => `<items count="${n + 1}">${Array.from({ length: n }, (_, i) => `<item x="${i}"/>`).join('')}<item t="default"/></items>`
  const numberField = (name: string, values: number[], integer: boolean) =>
    `<cacheField name="${name}" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1"${integer ? ' containsInteger="1"' : ''} minValue="${Math.min(...values)}" maxValue="${Math.max(...values)}"/></cacheField>`
  const cacheXml = `${XML}<pivotCacheDefinition xmlns="${SML}" xmlns:r="${OFFICE_REL}" r:id="rId1" refreshOnLoad="0" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="${orders.length}">` +
    `<cacheSource type="worksheet"><worksheetSource ref="A1:E${last}" sheet="Orders"/></cacheSource><cacheFields count="5">` +
    numberField('Order', orders.map((o) => o.id), true) +
    `<cacheField name="Region" numFmtId="0"><sharedItems count="${regions.length}">${regions.map((v) => `<s v="${v}"/>`).join('')}</sharedItems></cacheField>` +
    `<cacheField name="Product" numFmtId="0"><sharedItems count="${products.length}">${products.map((v) => `<s v="${v}"/>`).join('')}</sharedItems></cacheField>` +
    numberField('Units', orders.map((o) => o.units), true) +
    numberField('Sales', orders.map((o) => o.sales), true) +
    '</cacheFields></pivotCacheDefinition>'
  const recordsXml = `${XML}<pivotCacheRecords xmlns="${SML}" count="${orders.length}">` +
    orders.map((o) => `<r><n v="${o.id}"/><x v="${o.region}"/><x v="${o.product}"/><n v="${o.units}"/><n v="${o.sales}"/></r>`).join('') + '</pivotCacheRecords>'
  const pivotXml = `${XML}<pivotTableDefinition xmlns="${SML}" name="SalesPivot" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" grandTotalCaption="Grand Total" updatedVersion="8" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="8" outline="1" outlineData="1" multipleFieldFilters="0" rowHeaderCaption="Row Labels">` +
    `<location ref="A3:B${pivotEnd}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="5">` +
    '<pivotField showAll="0"/>' +
    `<pivotField axis="axisRow" showAll="0">${items(regions.length)}</pivotField>` +
    `<pivotField axis="axisRow" showAll="0">${items(products.length)}</pivotField>` +
    '<pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>' +
    `<rowFields count="2"><field x="1"/><field x="2"/></rowFields><rowItems count="${rowItems.length}">${rowItems.join('')}</rowItems>` +
    '<colItems count="1"><i/></colItems><dataFields count="1"><dataField name="Sum of Sales" fld="4" baseField="0" baseItem="0" numFmtId="164"/></dataFields>' +
    '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>'

  return writeXlsx([
    { name: 'Summary', rows: summaryRows, widths: [24, 16], rels: [{ id: 'rId1', type: `${OFFICE_REL}/pivotTable`, target: '../pivotTables/pivotTable1.xml' }] },
    { name: 'Orders', rows: orderRows, widths: [10, 10, 11, 9, 11], rels: [{ id: 'rId1', type: `${OFFICE_REL}/table`, target: '../tables/table1.xml' }], tableParts: ['rId1'] },
  ], {
    styles: CALIBRI_STYLES,
    theme: OFFICE_THEME,
    workbookTail: '<pivotCaches><pivotCache cacheId="1" r:id="rIdCache"/></pivotCaches>',
    workbookRels: [{ id: 'rIdCache', type: `${OFFICE_REL}/pivotCacheDefinition`, target: 'pivotCache/pivotCacheDefinition1.xml' }],
    parts: [
      { path: 'xl/tables/table1.xml', xml: tableXml, contentType: `${SML_CT}.table+xml` },
      { path: 'xl/pivotTables/pivotTable1.xml', xml: pivotXml, contentType: `${SML_CT}.pivotTable+xml` },
      { path: 'xl/pivotTables/_rels/pivotTable1.xml.rels', xml: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE_REL}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`, contentType: '' },
      { path: 'xl/pivotCache/pivotCacheDefinition1.xml', xml: cacheXml, contentType: `${SML_CT}.pivotCacheDefinition+xml` },
      { path: 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', xml: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE_REL}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`, contentType: '' },
      { path: 'xl/pivotCache/pivotCacheRecords1.xml', xml: recordsXml, contentType: `${SML_CT}.pivotCacheRecords+xml` },
    ],
  })
}

// ---------------------------------------------------------------------------
// Charts: the repo's synthetic chart gallery, one chart per family
// ---------------------------------------------------------------------------

/** Every natively drawn chart family in one Word document. */
const chartsDocx = () => chartGallery('docx')

// ---------------------------------------------------------------------------

const samples: Array<[string, () => Promise<Uint8Array> | Uint8Array]> = [
  ['quarterly-review.docx', reportDocx],
  ['operating-budget.xlsx', budgetXlsx],
  ['sales-ledger.xlsx', ledgerXlsx],
  ['sparkline-dashboard.xlsx', sparklineDashboardXlsx],
  ['store-scorecard.xlsx', scorecardXlsx],
  ['sales-pivot.xlsx', pivotXlsx],
  ['product-launch.pptx', launchPptx],
  ['chart-gallery.docx', chartsDocx],
  ['design-review.odt', notesOdt],
  ['beta-welcome.rtf', letterRtf],
]

mkdirSync(OUT, { recursive: true })
for (const [name, make] of samples) {
  const bytes = await make()
  writeFileSync(join(OUT, name), bytes)
  console.log(`${name.padEnd(24)} ${(bytes.length / 1024).toFixed(1).padStart(7)} KiB`)
}
