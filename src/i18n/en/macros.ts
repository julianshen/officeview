import type { Fmt } from '../types'

/** English for the macro source panel. */
export const macros = {
  'macros.button': 'Macros',
  'macros.loading': 'Loading VBA source viewer…',
  'macros.unavailable': 'VBA source viewer unavailable.',
  'macros.reading': 'Reading VBA source…',
  'macros.failed': 'VBA source unavailable. The project is invalid, too large or unsupported.',
  'macros.locked': 'VBA source withheld. The project is locked or its protection status is unknown.',
  'macros.none': 'No VBA modules found.',
  'macros.source': 'VBA source',
  'macros.module': 'Module',
  'macros.find': 'Find in modules',
  'macros.previous': 'Previous match',
  'macros.next': 'Next match',
  'macros.noMatches': 'No matches',
  'macros.location': ({ name, line }: { name: string; line: number }, f: Fmt) => `${name}, line ${f.num(line)}`,
  'macros.standard': ({ name }: { name: string }) => `${name} (standard)`,
  'macros.document': ({ name }: { name: string }) => `${name} (document)`,
  'macros.class': ({ name }: { name: string }) => `${name} (class)`,
  'macros.form': ({ name }: { name: string }) => `${name} (form)`,
  'macros.automatic': ({ names }: { names: readonly string[] }) => `Automatic procedure names (inactive): ${names.join(', ')}`,
}
