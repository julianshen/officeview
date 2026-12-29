// Shared formula text for Excel and the browser. Independent expectations live in the replay.
export const codes = [1,2,3,4,5,9,101,102,103,104,105,109]
export const columns = [
  'Orders[Total],Orders[Shipping]',
  'Data!D2:E5',
  'Orders[Total],Orders[Credits]',
  'Data!D2:E5,Data!E2:E5',
  'Orders[Total],Orders[Shipping],Orders[Code]',
  'Orders[Shipping],Orders[Shipping]',
]
export function dashboardFormulas() {
  return columns.flatMap((fields, i) => codes.map((code, j) => ({
    ref: 'ABCDEF'[i] + (j + 1), formula: 'SUBTOTAL(' + code + ',' + fields + ')',
  })))
}
