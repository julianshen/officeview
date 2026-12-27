// Fixed synthetic inputs only. Never take formulas or workbook paths from a caller.
import JSZip from 'jszip'
import { buildXlsx, type XlsxCellSpec } from '../src/testdata/ooxml-builders'
import business from './vba-native-cases.json'

export interface Probe {
  id: string
  formula: string
  expected: number
  archive?: number
  // A date analogue is a comparison across APIs, not a claim that DATE is
  // implemented in reviewed chains. This expression goes only to the worker.
  dateExpression?: string
}

// Data!A1:B4 from the Excel 16.106.1 replay (including the duplicate key).
const inputs: Record<string, number | string | boolean> = {
  A1: 1, A2: 2, A3: 2, A4: 3, B1: 10, B2: 20, B3: 30, B4: 40,
}
const controls: Probe[] = [
  { archive: 1, id: 'sum', formula: 'SUM(A1:A4)', expected: 8 },
  { archive: 2, id: 'average', formula: 'AVERAGE(A1:A4)', expected: 2 },
  { archive: 3, id: 'count', formula: 'COUNT(A1:A4)', expected: 4 },
  { archive: 6, id: 'sumif', formula: 'SUMIF(A1:A4,">1",B1:B4)', expected: 90 },
  { archive: 7, id: 'countifs', formula: 'COUNTIFS(A1:A4,">=2",B1:B4,"<40")', expected: 2 },
  { archive: 8, id: 'xlookup', formula: 'XLOOKUP(2,A1:A4,B1:B4)', expected: 20 },
  { archive: 10, id: 'match', formula: 'MATCH(2,A1:A4,0)', expected: 2 },
  { archive: 11, id: 'index', formula: 'INDEX(A1:B4,3,2)', expected: 30 },
  { archive: 51, id: 'sumproduct', formula: 'SUMPRODUCT(A1:A4,B1:B4)', expected: 230 },
  { archive: 12, id: 'date-1900', formula: 'DATE(1900,2,29)', dateExpression: 'DateSerial(1900,2,29)', expected: 61 },
  { archive: 13, id: 'date-leap', formula: 'DATEVALUE("2024-02-29")', dateExpression: 'DateSerial(2024,2,29)', expected: 45351 },
  { id: 'month-end', formula: 'EDATE(DATE(2024,1,31),1)', dateExpression: 'DateAdd("m",1,DateSerial(2024,1,31))', expected: 45351 },
  { id: 'year-end', formula: 'DATE(2024,12,31)+1', dateExpression: 'DateAdd("d",1,DateSerial(2024,12,31))', expected: 45658 },
  { id: 'vlookup', formula: 'VLOOKUP(2,A1:B4,2,FALSE)', expected: 20 },
  { id: 'boundary', formula: 'I1-0.3', expected: 0 },
  { id: 'within-cell', formula: '(0.1+0.2)-0.3', expected: 5.55111512312578e-17 },
]
const allowed = new Set(['AVERAGE', 'MIN', 'MAX', 'COUNT', 'SUM', 'ROUND', 'ROUNDUP', 'ROUNDDOWN',
  'MATCH', 'VLOOKUP', 'XLOOKUP', 'INDEX', 'SUMPRODUCT', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS',
  'AVERAGEIF', 'AVERAGEIFS', 'MINIFS', 'MAXIFS', 'DATE', 'DATEVALUE', 'EDATE'])

export const probes: Probe[] = [...controls, ...business.map(({ id, inputs: data, formula, expected }, i) => {
  const row = controls.length + i + 1
  for (const [key, value] of Object.entries(data)) {
    if (!/^[A-H]1$/.test(key) || value === undefined) throw Error(id)
    if (typeof value === 'string' && /[<>]/.test(value)) throw Error('unsupported cell text in ' + id)
    inputs[key[0] + row] = value
  }
  return { id, formula: formula.replace(/"[^"]*"|\b[A-H]1\b/g, token => token.startsWith('"') ? token : token[0] + row), expected }
})]

function worksheetFormula(text: string) {
  // Reject external references, DDE, names and functions outside the probe list.
  const code = text.replace(/"[ A-Za-z0-9.<>=-]*"/g, '0')
  if (!/^[A-Z0-9.,:()+*/-]+$/.test(code)) throw Error('unexpected formula syntax')
  for (const [token] of code.matchAll(/[A-Z]+[0-9]*/g))
    if (!allowed.has(token) && token !== 'FALSE' && !/^[A-I][1-9]\d*$/.test(token)) throw Error('unexpected token ' + token)
  return text.replace(/\b(XLOOKUP|MAXIFS|MINIFS)\(/g, '_xlfn.$1(')
}

export async function probeBook(side: 'excel' | 'worker') {
  const strings: string[] = []
  const rows = probes.map(({ id, formula, dateExpression }, i) => {
    const r = i + 1, cells: XlsxCellSpec[] = []
    for (const col of 'ABCDEFGH') {
      const ref = col + r, value = inputs[ref]
      if (typeof value === 'string') cells.push({ ref, t: 's', v: strings.push(value) - 1 })
      else if (typeof value === 'boolean') cells.push({ ref, t: 'b', v: Number(value) })
      else if (value !== undefined) cells.push({ ref, v: value })
    }
    if (r === 1) cells.push({ ref: 'I1', formula: '0.1+0.2' })
    if (side === 'excel' || !dateExpression) cells.push({ ref: 'J' + r, formula: worksheetFormula(formula) })
    if (side === 'worker' && !dateExpression) cells.push({ ref: 'K' + r, formula: 'EchoValue(J' + r + ')' })
    if (!/^[a-z0-9-]+$/.test(id)) throw Error('invalid probe id')
    cells.push({ ref: 'L' + r, t: 's', v: strings.push(id) - 1 })
    if (r === 1) cells.push({ ref: 'Z1', formula: '37+5' })
    return { r, cells }
  })
  const zip = await JSZip.loadAsync(await buildXlsx([{ name: 'Data', rows }], strings))
  const path = 'xl/sharedStrings.xml'
  zip.file(path, (await zip.file(path)!.async('string')).replace(/<t>/g, '<t xml:space="preserve">'))
  // ZIP timestamps must not change the identity of the comparison inputs.
  zip.forEach((_, file) => { file.date = new Date(Date.UTC(2026, 0, 1)) })
  return zip.generateAsync({ type: 'uint8array' })
}
