// A number in parts is a zero-based field index. Strings are validated
// decimal literals or fixed punctuation. No arbitrary names survive here.
export interface CalculatedColumn {
  readonly col: number
  readonly formula: string
  readonly parts: readonly (string | number)[]
}

export function calculatedColumn(formula: string, col: number, table: string, titles: readonly string[]): CalculatedColumn | undefined {
  if (formula.length > 512) return
  const parts: (string | number)[] = []
  let pos = 0
  function spaces() {
    while (pos < formula.length && /\s/.test(formula[pos])) pos++
  }
  // Keep the original grouping. Precedence, arithmetic, rounding and
  // charging are handled once by the normal formula planner and worker.
  function expression(depth: number): boolean {
    if (depth > 16) return false
    for (;;) {
      spaces()
      if (formula[pos] === '-') {
        parts.push('-')
        pos++
        spaces()
      }
      const rest = formula.slice(pos)
      const field = /^([a-z_][a-z0-9_]*)?\[(?:@([a-z0-9_ ]+)|\[#This Row\],\[([a-z0-9_ ]+)\])\]/i.exec(rest)
      if (field) {
        if (field[1] && field[1].toUpperCase() !== table.toUpperCase()) return false
        const name = (field[2] ?? field[3]).toUpperCase()
        const index = titles.findIndex(title => title.toUpperCase() === name)
        if (index < 0) return false
        parts.push(index)
        pos += field[0].length
      } else if (rest[0] === '(' || /^ROUND\(/i.test(rest)) {
        const round = rest[0] !== '('
        parts.push(round ? 'ROUND(' : '(')
        pos += round ? 6 : 1
        if (!expression(depth + 1)) return false
        if (round) {
          const digits = /^,\s*(-?\d{1,2})\s*/.exec(formula.slice(pos))
          if (!digits || Math.abs(Number(digits[1])) > 15) return false
          parts.push(', ' + digits[1])
          pos += digits[0].length
        }
        if (formula[pos++] !== ')') return false
        parts.push(')')
      } else {
        const literal = /^(?:\d+\.)?\d+/.exec(rest)?.[0]
        if (!literal || literal.replace('.', '').length > 15) return false
        parts.push(literal)
        pos += literal.length
      }
      spaces()
      const op = formula[pos]
      if (!op || !'+-*/'.includes(op)) return true
      parts.push(' ' + op + ' ')
      pos++
    }
  }
  if (!expression(0) || pos !== formula.length || !parts.some(p => typeof p === 'number')) return
  return Object.freeze({ col, formula, parts: Object.freeze(parts) })
}

// Check all definitions, including fields that today's filter will hide.
// Resolve forward edges as well as references to earlier columns.
export function acyclic(columns: readonly CalculatedColumn[]): boolean {
  const byIndex = new Map(columns.map(c => [c.col, c]))
  const done = new Set<number>(), active = new Set<number>()
  function visit(column: CalculatedColumn): boolean {
    if (done.has(column.col)) return true
    if (active.has(column.col)) return false
    active.add(column.col)
    for (const p of column.parts) {
      const next = typeof p === 'number' && byIndex.get(p)
      if (next && !visit(next)) return false
    }
    active.delete(column.col)
    done.add(column.col)
    return true
  }
  return columns.every(visit)
}
