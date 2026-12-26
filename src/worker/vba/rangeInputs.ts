// Numeric snapshots of the Range arguments of the chain call being evaluated.
// index is the zero-based argument position, counting scalar arguments.
// offset is zero-based and row-major. Only the outermost call reads these.
export interface RangeInputs {
  rows(index: number): number
  cols(index: number): number
  value(index: number, offset: number): number
}
// Single reads a whole one-cell range, Cell one position and Current the
// cell of the enclosing For Each.
export enum InputOp { None, Rows, Columns, Count, Single, Cell, Current }
