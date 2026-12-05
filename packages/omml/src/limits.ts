/** Hard limits on a parsed equation. Each is accepted at its value and refused one past it. */
export const OMML_LIMITS = {
  /** Math structures nested inside one another. */
  mathDepth: 64,
  /** MathNodes (runs and structures) in one tree. */
  nodes: 20_000,
  /** UTF-16 code units across all runs. */
  textLength: 100_000,
  matrixRows: 100,
  matrixColumns: 100,
  matrixCells: 2_500,
  eqArrRows: 1_000,
} as const
