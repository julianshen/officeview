import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { parseXlsx } from '../src/xlsx/parse'
import { controlsFor } from '../src/xlsx/vba/bindings'

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const VML_NS = 'urn:schemas-microsoft-com:vml'
const EXCEL_NS = 'urn:schemas-microsoft-com:office:excel'

const anchor = (body: string, cx = 952500, cy = 381000, x = 95250, y = 190500) =>
  `<xdr:absoluteAnchor><xdr:pos x="${x}" y="${y}"/><xdr:ext cx="${cx}" cy="${cy}"/>${body}<xdr:clientData/></xdr:absoluteAnchor>`

const sp = (idAttr: string, macroAttr: string, spPrBody = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>') =>
  `<xdr:sp ${macroAttr}><xdr:nvSpPr><xdr:cNvPr ${idAttr}/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${spPrBody}</xdr:spPr></xdr:sp>`

const pic = (idAttr: string, macroAttr: string) =>
  `<xdr:pic ${macroAttr}><xdr:nvPicPr><xdr:cNvPr ${idAttr}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill/><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`

const vmlButton = (id: string | undefined, style: string, fmla: string, objectType = 'Button', extraShapeAttrs = '', extraClientAttrs = '') =>
  `<v:shape${id === undefined ? '' : ` id="${id}"`} style="${style}"${extraShapeAttrs}><x:ClientData ObjectType="${objectType}"${extraClientAttrs}><x:FmlaMacro>${fmla}</x:FmlaMacro></x:ClientData></v:shape>`

async function loadWorkbook(opts: { drawing?: string; vml?: string; sheets?: number }) {
  const sheetSpecs = Array.from({ length: opts.sheets ?? 1 }, (_, i) => ({
    name: `Sheet${i + 1}`,
    rows: [{ r: 1, cells: [{ ref: 'A1', v: i + 1 }] }],
  }))
  const base = await buildXlsx(sheetSpecs)
  const zip = await JSZip.loadAsync(base)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  const refs: string[] = []
  const rels: string[] = []
  const parts: Record<string, string> = {}

  if (opts.drawing) {
    refs.push('<drawing r:id="rDr"/>')
    rels.push(`<Relationship Id="rDr" Type="${REL_NS}/drawing" Target="../drawings/drawing1.xml"/>`)
    parts['xl/drawings/drawing1.xml'] =
      `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${A_NS}" xmlns:mc="${MC_NS}" xmlns:future="urn:example:future" xmlns:ext="urn:example:foreign" mc:Ignorable="ext">${opts.drawing}</xdr:wsDr>`
  }
  if (opts.vml) {
    refs.push('<legacyDrawing r:id="rVml"/>')
    rels.push(`<Relationship Id="rVml" Type="${REL_NS}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>`)
    parts['xl/drawings/vmlDrawing1.vml'] =
      `<xml xmlns:v="${VML_NS}" xmlns:x="${EXCEL_NS}" xmlns:ext="urn:example:foreign">${opts.vml}</xml>`
  }
  parts['xl/worksheets/sheet1.xml'] = sheetXml
    .replace('<worksheet ', `<worksheet xmlns:r="${REL_NS}" `)
    .replace('</worksheet>', `${refs.join('')}</worksheet>`)
  parts['xl/worksheets/_rels/sheet1.xml.rels'] =
    `<Relationships xmlns="${PKG_REL_NS}">${rels.join('')}</Relationships>`

  const bytes = await asVariant(base, 'xlsm', { parts })
  return parseXlsx(await OfficePackage.load(bytes))
}

describe('VML button and DrawingML macro control identity', () => {
  it('excludes grouped, compatibility-branch, non-shape, rotated, invalid-transform, zero-size and foreign DrawingML controls', async () => {
    const drawing = [
      anchor(pic('id="10" name="RunPic"', 'macro="[0]!Book.Clear"')),
      anchor(
        `<xdr:grpSp macro="Book.Clear"><xdr:nvGrpSpPr><xdr:cNvPr id="11" name="Grp"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
        `<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="381000"/><a:chOff x="0" y="0"/><a:chExt cx="952500" cy="381000"/></a:xfrm></xdr:grpSpPr>` +
        `${sp('id="12" name="ChildSp"', 'macro="Book.Clear"')}</xdr:grpSp>`,
      ),
      anchor(
        `<mc:AlternateContent><mc:Choice Requires="a">${sp('id="13" name="ChoiceSp"', 'macro="Book.Clear"')}</mc:Choice>` +
        `<mc:Fallback>${sp('id="14" name="UnusedFallback"', 'macro="Book.Clear"')}</mc:Fallback></mc:AlternateContent>`,
      ),
      anchor(
        `<mc:AlternateContent><mc:Choice Requires="future">${sp('id="15" name="UnusedChoice"', 'macro="Book.Clear"')}</mc:Choice>` +
        `<mc:Fallback>${sp('id="16" name="FallbackSp"', 'macro="Book.Clear"')}</mc:Fallback></mc:AlternateContent>`,
      ),
      anchor(`<xdr:cxnSp macro="Book.Clear"><xdr:nvCxnSpPr><xdr:cNvPr id="17" name="Conn"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr/></xdr:cxnSp>`),
      anchor(`<xdr:graphicFrame macro="Book.Clear"><xdr:nvGraphicFramePr><xdr:cNvPr id="18" name="Frame"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="urn:example"/></a:graphic></xdr:graphicFrame>`),
      anchor(sp('id="19" name="Rotated"', 'macro="Book.Clear"', '<a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>')),
      anchor(sp('id="20" name="BadXfrm"', 'macro="Book.Clear"', '<a:xfrm><a:off x="bad" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>')),
      anchor(sp('name="NoId"', 'macro="Book.Clear"')),
      anchor(sp('id="21" name="ZeroWidth"', 'macro="Book.Clear"'), 0, 381000),
      anchor(sp('id="22" name="ForeignIdx"', 'macro="[1]!Book.Clear"')),
      anchor(sp('id="23" name="ForeignBook"', 'macro="Other.xlsm!Book.Clear"')),
    ].join('')

    const doc = await loadWorkbook({ drawing, sheets: 2 })
    expect(controlsFor(doc.sheets[0])).toEqual([
      { binding: { module: 'book', name: 'clear' }, label: 'RunPic', drawingIndex: 0, x: 10, y: 20, width: 100, height: 40 },
    ])
    expect(controlsFor(doc.sheets[1])).toEqual([])
  })

  it('rejects non-Button, ambiguous-ClientData, grouped, hidden, rotated, malformed-style and foreign VML controls', async () => {
    const validStyle = 'position:absolute;margin-left:15pt;margin-top:30pt;width:60pt;height:18pt'
    const foreignMacros = [
      "'[0]'!Total",
      "'Book.xlsm'!Total",
      '[0]!Sheet1!Total',
      '[0]!A.B.C',
      ' [0]!Total',
      '[0]!Total ',
      '[00]!Total',
      '_Hidden',
      'Module1.',
      '[0]!',
    ]
    const vml = [
      vmlButton('ValidBtn', validStyle, '[0]!Book.Run_1'),
      vmlButton('CheckBtn', validStyle, '[0]!Total', 'CheckBox'),
      vmlButton('NoteBtn', validStyle, '[0]!Total', 'Note'),
      `<v:shape id="TwoClients" style="${validStyle}"><x:ClientData ObjectType="Button"><x:FmlaMacro>Total</x:FmlaMacro></x:ClientData><x:ClientData ObjectType="Button"><x:FmlaMacro>Clear</x:FmlaMacro></x:ClientData></v:shape>`,
      `<v:group id="Grp" style="${validStyle}">${vmlButton('GroupedBtn', validStyle, 'Total')}</v:group>`,
      vmlButton('VisHidden', `${validStyle};visibility:hidden`, 'Total'),
      vmlButton('DispNone', `${validStyle};display:none`, 'Total'),
      vmlButton('RotBtn', `${validStyle};rotation:45`, 'Total'),
      vmlButton('RelPos', 'position:relative;margin-left:15pt;margin-top:30pt;width:60pt;height:18pt', 'Total'),
      vmlButton('PxUnits', 'position:absolute;margin-left:15pt;margin-top:30pt;width:80px;height:18pt', 'Total'),
      vmlButton('NegLeft', 'position:absolute;margin-left:-5pt;margin-top:30pt;width:60pt;height:18pt', 'Total'),
      vmlButton('ZeroHeight', 'position:absolute;margin-left:15pt;margin-top:30pt;width:60pt;height:0pt', 'Total'),
      vmlButton('HugeWidth', 'position:absolute;margin-left:15pt;margin-top:30pt;width:9000000pt;height:18pt', 'Total'),
      vmlButton(undefined, validStyle, 'Total'),
      vmlButton('X'.repeat(129), validStyle, 'Total'),
      vmlButton('LongStyle', `${validStyle};${'a:b;'.repeat(260)}`, 'Total'),
      ...foreignMacros.map((fmla, i) => vmlButton(`Foreign${i}`, validStyle, fmla)),
    ].join('')

    const doc = await loadWorkbook({ vml })
    expect(controlsFor(doc.sheets[0])).toEqual([
      { binding: { module: 'book', name: 'run_1' }, label: 'ValidBtn', x: 20, y: 40, width: 80, height: 24, legacy: true },
    ])
  })

  const style = 'position:absolute;margin-left:10pt;margin-top:10pt;width:50pt;height:20pt'
  const good = vmlButton('Ready', style, 'Book.Clear')
  it.each(['Visibility:hidden', 'DISPLAY:none', 'Rotation:90'])('rejects mixed-case style %s', async field => {
    const vml = good + vmlButton('Blocked', style + ';' + field, '[0]!Total')
    const doc = await loadWorkbook({ vml })
    expect(controlsFor(doc.sheets[0]).map(c => c.label)).toEqual(['Ready'])
  })

  it.each([
    'macro="[1]!ExternalMacro" ext:macro="Book.Clear"',
    'ext:macro="Book.Clear" macro="[1]!ExternalMacro"',
    'ext:macro="Book.Clear"',
  ])('does not bind a qualified macro attribute in %s', async attributes => {
    const drawing = anchor(sp('id="2" name="Foreign"', attributes))
    const doc = await loadWorkbook({ drawing, vml: good })
    expect(controlsFor(doc.sheets[0]).map(c => c.label)).toEqual(['Ready'])
  })

  it('rejects foreign attributes that would turn a hidden Note into a button', async () => {
    const vml = good + vmlButton('SpoofedNote', style + ';visibility:hidden', '[0]!Total',
      'Note', ` ext:style="${style}"`, ' ext:ObjectType="Button"')
    const doc = await loadWorkbook({ vml })
    expect(controlsFor(doc.sheets[0]).map(c => c.label)).toEqual(['Ready'])
  })

  it.each([sp('id="2" name="HiddenShape" hidden="1"', 'macro="Book.Clear"'),
    pic('id="3" name="HiddenPic" hidden="true"', 'macro="[0]!Total"')])('excludes hidden DrawingML controls %#', async shape => {
    const drawing = anchor(shape) + anchor(sp('id="4" name="Visible" hidden="0"', 'macro="Book.Clear"'))
    const doc = await loadWorkbook({ drawing })
    expect(controlsFor(doc.sheets[0]).map(c => c.label)).toEqual(['Visible'])
  })
})
