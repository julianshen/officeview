// The Excel control and browser fixture share formulas and inputs, never results.
export const headers = ['Status', 'Price', 'Quantity', 'Discount', 'TaxRate', 'Gross', 'Net', 'Tax']
export const rows = [
  ['Unpaid', 12.5, 3, 0.15, 0.1],
  ['Paid', 999, 9, 0.5, 0.1],
  ['Unpaid', -12.5, 1, 0.15, 0.1],
  ['Unpaid', 0, 4, 0, 0.2],
  ['Unpaid', 1.25, 1, 0.5, 0.5],
]
export const fields = [
  'Orders[[#This Row],[Price]]*Orders[[#This Row],[Quantity]]',
  'ROUND(Orders[[#This Row],[Gross]]*(1-Orders[[#This Row],[Discount]]),2)',
  'ROUND(Orders[[#This Row],[Net]]*Orders[[#This Row],[TaxRate]],2)',
]
export const dashboard = {
  A1: 'SUBTOTAL(109,Orders[Gross])',
  B1: 'ROUND(SUBTOTAL(109,Orders[Net]),2)',
  C1: 'ROUND(SUBTOTAL(109,Orders[Tax]),2)',
  D1: 'ROUND(SUBTOTAL(109,Orders[Net],Orders[Tax]),2)',
  E1: 'ROUND(SUBTOTAL(109,Data!G2:H6),2)',
  F1: 'SUBTOTAL(102,Orders[Tax])',
}

export const invoiceScales = [
  [11,11], [12,12], [50,50], [100,100], [101,101], [250,250], [250,100], [250,4],
] as const
// Each large control uses the same source file with and without an active filter.
export const largeInvoices = [[250,125], [500,250], [1000,250]] as const
export const browserInvoices = [...invoiceScales, ...largeInvoices, [1000,1000], [1001,250]] as const
// Additional planner boundary without a native Excel recording.
export const halfVisible = [1000,500] as const
export type InvoiceScale = typeof browserInvoices[number] | typeof halfVisible

export function invoiceLayout(scale?: InvoiceScale) {
  if (!scale) return { rows, dashboard }
  const [size, visible] = scale
  // Spread hidden rows through the body. Keep the first row visible for
  // the price correction and vary the amounts to expose row mix-ups.
  const lines = Array.from({ length: size }, (_, i) => {
    const status = Math.ceil((i + 1) * visible / size) > Math.ceil(i * visible / size) ? 'Unpaid' : 'Paid'
    const [, price, quantity, discount, tax] = rows[i % rows.length]
    const delta = i % rows.length === 1 ? Math.floor(i / rows.length) / 4 : 0
    return [status, Number(price) + delta, quantity, discount, tax]
  })
  return { rows: lines, dashboard: { ...dashboard, E1: 'ROUND(SUBTOTAL(109,Data!G2:H' + (size + 1) + '),2)' } }
}
