// Grow rect (first row, first column, last row, last column) from one cell
// until every cell around it, corners included, is blank or off the sheet.
// Each side remembers the span it has scanned, so a region of n cells takes
// O(n) visits in any shape. grown runs after each step and may refuse.
export function growRegion(rect: Int32Array, spans: Int32Array, lastRow: number, lastCol: number,
  filled: (row: number, col: number) => boolean, grown: () => void) {
  // An empty span has its end before its start.
  for (let side = 0; side < 4; side++) spans.set([1, 0], side * 2)
  for (let changed = true; changed;) {
    changed = false
    // Top, left, bottom, right: even sides are rows, and the last two grow.
    for (let side = 0; side < 4; side++) {
      const column = side % 2 === 1, step = side < 2 ? -1 : 1, line = rect[side] + step
      if (line < 1 || line > (column ? lastCol : lastRow)) continue
      const axis = column ? 0 : 1
      const from = Math.max(1, rect[axis] - 1), to = Math.min(column ? lastRow : lastCol, rect[axis + 2] + 1)
      const seenFrom = spans[side * 2], seenTo = spans[side * 2 + 1]
      let hit = false
      for (let i = from; i <= to && !hit; i++) {
        if (i >= seenFrom && i <= seenTo) i = seenTo
        else hit = column ? filled(i, line) : filled(line, i)
      }
      spans.set(hit ? [1, 0] : [from, to], side * 2)
      if (!hit) continue
      rect[side] = line
      changed = true
      grown()
    }
  }
}
