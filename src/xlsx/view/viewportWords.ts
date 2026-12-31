import type { DrawnWords } from '../../drawing/drawnText'
import { COARSE_NOTICE } from './viewport'

/** The notices painted in place of cells, in the reader's language. */
export interface ViewportWords {
  loading: string
  coarse: string
  noLayout: string
  failed: string
  /** What is painted when memory ran out, for the engine's English sentence. */
  memory: (message: string) => string
  /** For the text inside the drawings: a chart's card, a timeline's labels. */
  drawn?: DrawnWords
}
export const VIEWPORT_WORDS: ViewportWords = {
  loading: 'Loading…', coarse: COARSE_NOTICE, noLayout: 'This sheet cannot be laid out', failed: 'Cells could not be loaded', memory: message => message,
}
/** Paints one notice. A translated one can be longer than the English, so it is narrowed to end 8 px before `right`. */
export function paintNoticeText(ctx: CanvasRenderingContext2D, text: string, x: number, y: number, right: number, translated: boolean): void {
  if (translated) ctx.fillText(text, x, y, Math.max(1, right - 8 - x))
  else ctx.fillText(text, x, y)
}
