import { MacroError, type Syntax } from './syntax'

export enum OnError { Off, Next, Label }
export enum ResumeAt { Retry, Next, Label }
export enum ErrOp { Number = 1, Description, Clear }

// The VBA number of a trappable error, or zero. The list is closed: a limit,
// refusal, protected cell or internal failure always ends the run.
export function errorNumber(error: unknown, worksheet: boolean, zeroDividend: boolean) {
  if (!(error instanceof MacroError) || error.fault !== 'Runtime') return 0
  if (worksheet) return error.feature === 'lookup not found' || error.feature === 'division by zero' ? 1004 : 0
  switch (error.feature) {
    case 'overflow': return 6
    // VBA reports 0 / 0 as an overflow.
    case 'division by zero': return zeroDividend ? 6 : 11
    case 'array subscript': case 'unallocated array': return 9
    default: return 0
  }
}

// VBA has one Err object for the whole run.
export class ErrState {
  private value = 0
  private known = true
  constructor(private readonly s: Syntax) {}
  set(value: number) {
    this.value = value
    this.known = true
  }
  // Whether a returning procedure clears an earlier error is not settled, so
  // Err cannot be read again until something sets or clears it.
  returned() {
    if (this.value) this.known = false
  }
  number(t: number) {
    if (!this.known) this.s.fail('Unsupported', 'Err after call', t)
    return this.value
  }
  description(t: number) {
    switch (this.number(t)) {
      case 0: return ''
      case 6: return 'Overflow'
      case 9: return 'Subscript out of range'
      case 11: return 'Division by zero'
      // The text of 1004 names the worksheet function.
      default: return this.s.fail('Unsupported', 'Err.Description', t)
    }
  }
}
