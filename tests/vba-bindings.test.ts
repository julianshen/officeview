import { expect, it } from 'vitest'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { readProject } from '../src/core/vba/source'
import { parseXlsx } from '../src/xlsx/parse'
import { bindButtons, controlsFor, localBinding } from '../src/xlsx/vba/bindings'
import { businessWorkbook } from './helpers/vba-workbook'
import { fixture, metadata } from './helpers/vba-fixture'

it('uses the exact local drawing and button independently of the detection report', async () => {
  const doc = await parseXlsx(await OfficePackage.load(await businessWorkbook()))
  doc.macros![0].bindings = []
  const sheet = doc.sheets[0]
  expect(controlsFor(sheet).map(c => [c.label, c.binding])).toEqual([
    ['Submit', { name: 'total' }], ['New order', { module: 'book', name: 'clear' }],
  ])
  expect(controlsFor(JSON.parse(JSON.stringify(sheet)))).toEqual([])
  for (const formula of ['<FmlaMacro>A</FmlaMacro><FmlaMacro>B</FmlaMacro>', '<FmlaMacro>A<child/></FmlaMacro>']) {
    bindButtons(sheet, parseXmlOrdered('<xml xmlns="urn:schemas-microsoft-com:vml"><shape id="Bad" style="position:absolute;margin-left:3pt;margin-top:1pt;width:2pt;height:3pt"><ClientData xmlns="urn:schemas-microsoft-com:office:excel" ObjectType="Button">' + formula + '</ClientData></shape></xml>'))
    expect(controlsFor(sheet)).toHaveLength(2)
  }
})
it.each(['', 'Sheet1!Run', '[1]!DoIt', 'Other.xlsm!Book.Main', 'Run(1)', 'Run()', 'M..Run', 'A'.repeat(256), '[0]!Book.Main\n', 'A B'])('refuses nonlocal or malformed binding %j', name => {
  expect(localBinding(name)).toBeUndefined()
})
it('does not offer execution when the project and directory disagree about standard modules', () => {
  expect(() => readProject(fixture(metadata, 3, 1252, 'Sub Test()\r\nEnd Sub'), true)).toThrow()
  expect(() => readProject(fixture(metadata.replace('Document=Book/&H00000000', 'Module=Book')), true)).toThrow()
})
