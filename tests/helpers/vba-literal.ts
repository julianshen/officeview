import { buildVbaCase, define } from './vba-cases'

// A targeted control outside all workflow manifests. The 16-digit VBA
// literal and the stored value stay exact. Only a worksheet literal loses 6.
export function literalBook(args = '4503599627370496') {
  return buildVbaCase(define({
    workflow: 'F0', entry: 'Gap', target: { cell: 'B2' },
    source: ['Function Gap(ByVal n As Double) As Double',
      'Gap = n - 4503599627370496.0', 'End Function'].join('\r\n'),
    formulas: { B2: 'Gap(' + args + ')', C2: 'Gap(A2)', D2: 'Gap(4503599627370496)+0' },
  }, 'literal', { A2: 4503599627370496, B2: -99, C2: -99, D2: -99 }, { B2: -6 }))
}
