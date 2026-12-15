import type { ViewerKind } from 'officeview'

export function locate(kind: ViewerKind, page: number, sheet?: string): Record<string, unknown> {
  if (sheet !== undefined) return { sheet, sheet_number: page + 1 }
  if (kind === 'sheets') return { sheet_number: page + 1 }
  return kind === 'slides' ? { slide: page + 1 } : { page: page + 1 }
}
