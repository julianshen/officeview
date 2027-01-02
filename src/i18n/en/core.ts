import { MACRO_NOTICE } from '../../core/macros'
import { PYTHON_NOTICE } from '../../core/python'

/** English for the text the main file shows. */
export const core = {
  'core.viewer': 'Document viewer',
  'core.page': ({ w, h }: { w: number; h: number }) => `page ${w}x${h}`,
  'core.sheetLoading': 'Loading spreadsheet viewer…',
  'core.sheetFailed': 'Spreadsheet viewer could not load. Reload to retry.',
  'core.macros': MACRO_NOTICE,
  'core.python': PYTHON_NOTICE,
  'core.showFailed': 'Slideshow could not load. Reload to retry.',
  'core.tooLarge': ({ name }: { name: string }) => `Sheet "${name}" is too large for a static image.`,
  'core.tooLargeWhy': 'This sheet is too large to export as one image.',
  'core.tooLargeFix': 'Choose a range or print selected pages.',
  'core.showNoMemory': 'The slideshow workspace cannot hold the output surface',
}
