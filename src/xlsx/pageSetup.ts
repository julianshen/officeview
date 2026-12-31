/**
 * A sheet's print setup, read the same way by the resident parser and the paged reader: `<pageSetup>` with
 * `<sheetPr><pageSetUpPr fitToPage>`, and `<pageMargins>` (Excel's defaults, in inches, where it is absent).
 */
import type { XlsxPageMargins, XlsxPageSetup } from './types'

type Attrs = Record<string, unknown>
const num = (v: unknown): number | undefined => {
  const n = typeof v === 'string' ? parseFloat(v) : NaN
  return Number.isFinite(n) ? n : undefined
}

/** `<pageSetup>` attributes and the sheet's `fitToPage` flag (undefined: the element is absent). */
export function pageSetupFrom(a: Attrs, fitToPage: unknown): XlsxPageSetup {
  return {
    ...(num(a.paperSize) !== undefined ? { paperSizeId: num(a.paperSize) } : {}),
    ...(a.orientation === 'landscape' || a.orientation === 'portrait' ? { orientation: a.orientation } : {}),
    ...(num(a.scale) !== undefined ? { scale: num(a.scale) } : {}),
    ...(num(a.fitToWidth) !== undefined ? { fitToWidth: num(a.fitToWidth) } : {}),
    ...(num(a.fitToHeight) !== undefined ? { fitToHeight: num(a.fitToHeight) } : {}),
    ...(fitToPage === '1' || fitToPage === 'true' ? { fitToPage: true } : fitToPage !== undefined ? { fitToPage: false } : {}),
  } as XlsxPageSetup
}

/** `<pageMargins>` attributes, with Excel's defaults for what is absent or not a margin. */
export function pageMarginsFrom(a: Attrs): XlsxPageMargins {
  const inches = (v: unknown, fallback: number): number => {
    const n = typeof v === 'string' ? parseFloat(v) : NaN
    return Number.isFinite(n) && n >= 0 ? n : fallback
  }
  return {
    left: inches(a.left, 0.7), right: inches(a.right, 0.7),
    top: inches(a.top, 0.75), bottom: inches(a.bottom, 0.75),
    header: inches(a.header, 0.3), footer: inches(a.footer, 0.3),
  }
}
