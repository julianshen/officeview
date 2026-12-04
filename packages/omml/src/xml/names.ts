/** Office Math namespace URIs: transitional first, then strict. */
export const M_NS: readonly string[] = ['http://schemas.openxmlformats.org/officeDocument/2006/math', 'http://purl.oclc.org/ooxml/officeDocument/math']
/** WordprocessingML main namespace URIs: transitional, strict. */
export const W_NS: readonly string[] = ['http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main']
/** DrawingML main namespace URIs: transitional, strict. */
export const A_NS: readonly string[] = ['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']

/**
 * The URIs an undeclared `m`, `w` or `a` prefix binds to, so a fragment copied out of a document (with its
 * declarations left behind) still reads. A declared prefix always wins.
 */
export const DEFAULT_PREFIXES: Readonly<Record<'m' | 'w' | 'a', string>> = { m: M_NS[0], w: W_NS[0], a: A_NS[0] }
