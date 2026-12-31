import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { readProject } from '../src/core/vba/source'
import { BUSINESS_CASES } from './helpers/vba-business-cases'
import { VBA_CASES } from './helpers/vba-cases'
import { excelCase, functionCells, vbaProject } from '../scripts/vba-excel-project'
import { parseProbe } from '../scripts/vba-excel-run'

// The generated project must carry each case's source text unchanged. No Excel here.
it('keeps every benchmark source byte for byte in module Book', () => {
  for (const item of [...VBA_CASES, ...BUSINESS_CASES]) {
    const project = readProject(vbaProject(item.source, item.lines ? 2 : 1))
    if (project.protected) throw Error('protected')
    expect(project.modules.map(m => m.name)).toEqual(['ThisWorkbook', 'Sheet1', ...(item.lines ? ['Sheet2'] : []), 'Book', 'OvProbe'])
    expect(project.modules.find(m => m.name === 'Book')!.text).toBe('Attribute VB_Name = "Book"\r\n' + item.source)
  }
})

it('defers only the formulas that call the function and keeps padded text', async () => {
  const chain = VBA_CASES.find(c => c.id === 'F16-ordinary')!
  expect(functionCells(chain)).toEqual([['C2', "LineTotal('Order Lines'!A2:A3)"]])
  const sheet = await (await JSZip.loadAsync(await excelCase(chain))).file('xl/worksheets/sheet1.xml')!.async('string')
  expect(sheet).toContain('<c r="C2"><v>-1</v></c>')
  expect(sheet).toContain('<f>D2*2</f>')
  const padded = BUSINESS_CASES.find(c => c.id === 'B25-standard')!
  const strings = await (await JSZip.loadAsync(await excelCase(padded))).file('xl/sharedStrings.xml')!.async('string')
  expect(strings).toContain('<t xml:space="preserve">  box 007 </t>')
  expect(functionCells(padded)).toEqual([])
})

it('reads the probe without converting numbers through text', () => {
  const cells = parseProbe(['A1\tn\t3FB999999999999A\t0030002E0031\t-', 'B1\ts\t00410062\t00410062\tf', 'C1\tb\t1\t0054\t-', 'D1\tx\t2042\t0023\tf', 'E1\te\t\t\tf'].join('\n') + '\n')
  expect(cells.A1).toEqual({ kind: 'number', value: 0.1, text: '0.1', formula: false })
  expect(cells.B1).toEqual({ kind: 'text', value: 'Ab', text: 'Ab', formula: true })
  expect(cells.C1.value).toBe(true)
  expect(cells.D1.value).toBe('#N/A')
  expect(cells.E1).toEqual({ kind: 'blank', value: null, text: '', formula: true })
})
