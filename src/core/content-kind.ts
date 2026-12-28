/** Which Office format a package's content types name. Apart from the sniffer, so the main file does not load it. */
export type OfficeKind = 'docx' | 'xlsx' | 'pptx' | 'other'

/**
 * Main-part content types, by format: the plain document, its template (and,
 * for PowerPoint, its show), and the macro-enabled variant of each. A
 * macro-enabled package is read exactly like the plain one; its VBA project is
 * never opened here.
 */
const MAIN_CONTENT_TYPES: ReadonlyArray<readonly [Exclude<OfficeKind, 'other'>, readonly string[]]> = [
  ['docx', ['wordprocessingml.document.main', 'wordprocessingml.template.main', 'ms-word.document.macroEnabled.main', 'ms-word.template.macroEnabledTemplate.main']],
  ['xlsx', ['spreadsheetml.sheet.main', 'spreadsheetml.template.main', 'ms-excel.sheet.macroEnabled.main', 'ms-excel.template.macroEnabled.main']],
  ['pptx', ['presentationml.presentation.main', 'presentationml.template.main', 'presentationml.slideshow.main', 'ms-powerpoint.presentation.macroEnabled.main', 'ms-powerpoint.template.macroEnabled.main', 'ms-powerpoint.slideshow.macroEnabled.main']],
]

/** The format a main content type names anywhere in `text`, Word first, as the legacy loader tested them. */
export function mainContentKind(text: string): OfficeKind {
  for (const [kind, types] of MAIN_CONTENT_TYPES) if (types.some(type => text.includes(type))) return kind
  return 'other'
}
