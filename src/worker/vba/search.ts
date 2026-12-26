// The only Excel constants a macro can name, each in one argument position.
// Every other option of End and Find must be written out and is fixed.
export const constants = new Set(['xlup', 'xldown', 'xltoleft', 'xltoright',
  'xlvalues', 'xlwhole', 'xlbyrows', 'xlbycolumns', 'xlnext', 'xlprevious'])

// Range.End along one row or column with positions 1 to last. nearest gives
// the first occupied position after one, or zero.
export function endOf(from: number, last: number, step: number,
  filled: (at: number) => boolean, nearest: (at: number) => number) {
  const edge = step > 0 ? last : 1
  if (from === edge) return from
  if (!filled(from) || !filled(from + step)) return nearest(from) || edge
  let at = from + step
  while (at !== edge && filled(at + step)) at += step
  return at
}

// The first hit among count cells, starting after start and wrapping so that
// start itself comes last. Returns -1 without a hit.
export function findFrom(start: number, count: number, step: number, hit: (index: number) => boolean) {
  for (let i = 1; i <= count; i++) {
    const at = (start + step * i + count) % count
    if (hit(at)) return at
  }
  return -1
}

// Printable ASCII only. Excel reads * and ? as wildcards and ~ as an escape.
export const searchText = (what: string) => /^[ -~]{1,255}$/.test(what)
export const wildcard = (what: string) => /[*?~]/.test(what)

// Whether a cell's text equals what, both in ASCII. Undefined means that the
// text has other characters, whose case, width and accent rules are Excel's.
export function matches(text: string, what: string, matchCase: boolean): boolean | undefined {
  if (!/^[ -~]*$/.test(text)) return undefined
  return text === what || (!matchCase && text.toLowerCase() === what.toLowerCase())
}
