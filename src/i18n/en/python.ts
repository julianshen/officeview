import type { Fmt } from '../types'

/** English for the Python code panel. */
export const python = {
  'python.button': 'Python',
  'python.panel': 'Python in this workbook',
  'python.notRun': 'The code is shown for reading. It is not run.',
  'python.unread': 'The Python code in this file could not be read.',
  'python.startup': 'Start-up code',
  'python.startupChanged': 'Start-up code (changed by the author)',
  'python.value': 'Returns an Excel value',
  'python.object': 'Returns a Python object',
  'python.reads': ({ refs }: { refs: readonly string[] }, f: Fmt) => `Reads ${f.list(refs)}`,
  'python.noCode': 'The code for this cell is not in the file.',
  'python.noResult': 'No saved result.',
  'python.saved': ({ name }: { name: string }) => `Saved result: ${name}`,
  'python.preview': 'Saved preview',
  'python.picture': 'Saved picture',
  'python.more': ({ count }: { count: number }, f: Fmt) => count === 1 ? `${f.num(count)} more Python cell is not listed.` : `${f.num(count)} more Python cells are not listed.`,
}
