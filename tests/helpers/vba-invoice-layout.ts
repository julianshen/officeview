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
