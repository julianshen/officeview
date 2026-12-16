import type { ViewerController, ViewerKind } from 'officeview'

/**
 * Whether a sheets document names its sheets. A position or match that carries `sheet` says yes; otherwise the
 * outline decides (a units-mode streamed workbook has pages, not named sheets). Only asked for a sheets kind.
 */
export async function sheetsNamed(controller: ViewerController, sheet?: string): Promise<boolean> {
  if (sheet !== undefined || controller.where().sheet !== undefined) return true
  const outline = await controller.outline()
  return !('error' in outline) && outline.sheets !== undefined && outline.sheets.length > 0
}

export function locate(kind: ViewerKind, page: number, sheet: string | undefined, named: boolean): Record<string, unknown> {
  if (sheet !== undefined) return { sheet, sheet_number: page + 1 }
  if (kind === 'sheets' && named) return { sheet_number: page + 1 }
  return kind === 'slides' ? { slide: page + 1 } : { page: page + 1 }
}
