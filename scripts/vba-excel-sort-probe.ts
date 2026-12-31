// Measures desktop Excel's Range.Sort order and AutoFilter decimal matching with real VBA. Prints one JSON line per probe.
import { VBA_CASES } from '../tests/helpers/vba-cases'
import { excelReady, runCase } from './vba-excel-run'
const base = VBA_CASES.find(c => c.id === 'B8-ordinary')!
const col = (values: (string | number)[], header?: string) => {
  const input: Record<string, string | number> = {}
  const top = header ? 2 : 1
  if (header) { input.A1 = header; input.B1 = 'Row' }
  values.forEach((v, i) => { input['A' + (top + i)] = v; input['B' + (top + i)] = i + 1 })
  return input
}
const mixed = [10, 'b', 'A', 2, 'a', '10', 'B', 1.5]
const text = ['b', 'A', 'a', 'B', 'Z', '_x', '10', '9', 'a1', 'A-1', 'apple', 'Apple']
const amounts = [1.5, 1.25, '1.5', 2, 0.30000000000000004, 0.3, 1.255]
const flags = 'Dim r As Long\r\nFor r = 2 To 8\r\nCells(r, 3).Value = IIf(Rows(r).Hidden, "hidden", "shown")\r\nNext r\r\n'
const sub = (body: string) => 'Sub Go()\r\n' + body + 'End Sub\r\n'
const T: Record<string, [Record<string, string | number>, string]> = {
  'mixed-asc': [col(mixed), sub('Range("A1:B8").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlNo\r\n')],
  'mixed-desc': [col(mixed), sub('Range("A1:B8").Sort Key1:=Range("A1"), Order1:=xlDescending, Header:=xlNo\r\n')],
  'text-asc': [col(text), sub('Range("A1:B12").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlNo\r\n')],
  'text-desc': [col(text), sub('Range("A1:B12").Sort Key1:=Range("A1"), Order1:=xlDescending, Header:=xlNo\r\n')],
  'filter-eq-1.5': [col(amounts, 'Amt'), sub('Range("A1:B8").AutoFilter Field:=1, Criteria1:="1.5"\r\n' + flags)],
  'filter-eq-0.3': [col(amounts, 'Amt'), sub('Range("A1:B8").AutoFilter Field:=1, Criteria1:="=0.3"\r\n' + flags)],
  'filter-gt-1.25': [col(amounts, 'Amt'), sub('Range("A1:B8").AutoFilter Field:=1, Criteria1:=">1.25"\r\n' + flags)],
  'filter-lte-1.5': [col(amounts, 'Amt'), sub('Range("A1:B8").AutoFilter Field:=1, Criteria1:="<=1.5"\r\n' + flags)],
}
excelReady()
for (const name of process.argv.slice(2).length ? process.argv.slice(2) : Object.keys(T)) {
  const [input, source] = T[name]
  const r = await runCase({ ...base, id: 'probe-' + name, entry: 'Go', source, input, formulas: {}, changes: {}, expected: input } as any)
  const d = r.after.Data
  const rows = [...new Set(Object.keys(d).map(a => Number(a.slice(1))))].sort((a, b) => a - b)
  console.log(JSON.stringify({ name, rows: rows.map(n => [d['A' + n]?.kind === 'text' ? JSON.stringify(d['A' + n].value) : d['A' + n]?.value, d['B' + n]?.value, d['C' + n]?.value].filter(v => v !== undefined)) }))
}
