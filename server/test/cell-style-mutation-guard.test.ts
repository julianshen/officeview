import { expect, test } from 'bun:test'
import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import ts from 'typescript'

// Large-open-speed C3: under `shareCellStyles` (the server's tiles open), `parseXlsx` gives every cell of one stylesheet xf the same `style` object
// (borders, borderColors and fontCleared included), so a write into one cell's style would
// repaint every cell sharing it. This scan parses every file of `src/` and `server/src/` and
// refuses an in-place edit of a style; building a new style (`{ ...own, bold: true }`) and
// assigning a whole new object to `cell.style` are allowed (the latter is listed).
//
// It looks at the target of every `=`/compound assignment, `delete`, `++`/`--`, and the first
// argument of `Object.assign`/`defineProperty`/`defineProperties`/`setPrototypeOf`, through
// parentheses, `!`, `as` and `satisfies`, across line breaks and with `.x` or `['x']` access:
// - style-key-write: `<…>.style.<key>` or `<…>.style[<computed>]`, where <key> is one of
//   XlsxCellStyle's own keys (read from src/xlsx/types.ts), so DOM `el.style.top = …` stays out;
//   deeper paths (`cell.style.borders.left = …`) count too.
// - nested-key-write: `<…>.borders|borderColors|fontCleared.<anything>`.
// - style-object-write: an `Object.*` writer whose target is `<…>.style` or a nested object.
// Limits: a write through an alias (`const s = cell.style; s.bold = true`), a destructured
// binding or a helper that edits its argument is not seen.
const repo = fileURLToPath(new URL('../../', import.meta.url))

function sources(dir: string): string[] {
  return readdirSync(join(repo, dir), { withFileTypes: true }).flatMap((entry) => {
    const path = join(dir, entry.name)
    if (entry.isDirectory()) return entry.name === 'node_modules' ? [] : sources(path)
    return /\.tsx?$/.test(entry.name) && !/\.(test|spec)\.tsx?$/.test(entry.name) && !entry.name.endsWith('.d.ts') ? [path] : []
  })
}
const files = [...sources('src'), ...sources('server/src')].sort()

const types = readFileSync(join(repo, 'src/xlsx/types.ts'), 'utf8')
const body = types.slice(types.indexOf('export interface XlsxCellStyle {'))
const styleKeys = new Set([...body.slice(0, body.indexOf('\n}')).matchAll(/^ {2}([A-Za-z]\w*)\??:/gm)].map((m) => m[1]!))
const NESTED = new Set(['borders', 'borderColors', 'fontCleared'])
const WRITERS = new Set(['assign', 'defineProperty', 'defineProperties', 'setPrototypeOf'])

function strip(node: ts.Expression): ts.Expression {
  for (;;) {
    if (ts.isParenthesizedExpression(node) || ts.isNonNullExpression(node) || ts.isAsExpression(node) || ts.isSatisfiesExpression(node) || ts.isTypeAssertionExpression(node)) node = node.expression
    else return node
  }
}
/** An access's literal key (`.x`, `['x']`), or null for a computed one; undefined if not an access. */
function keyOf(node: ts.Expression): string | null | undefined {
  if (ts.isPropertyAccessExpression(node)) return node.name.text
  if (ts.isElementAccessExpression(node)) {
    const arg = strip(node.argumentExpression)
    return ts.isStringLiteralLike(arg) ? arg.text : null
  }
  return undefined
}
const receiver = (node: ts.Expression) => strip((node as ts.PropertyAccessExpression | ts.ElementAccessExpression).expression)

/** The hit kind when writing through `target` edits a style in place. */
function writeKind(target: ts.Expression): string | undefined {
  let node = strip(target)
  let key = keyOf(node)
  if (key === undefined) return undefined
  // Walk up the receivers: `a.style.borders.left` checks `borders` (nested), then `style`.
  for (;;) {
    const inner = receiver(node)
    const name = keyOf(inner)
    if (name === undefined) return undefined
    if (name !== null && NESTED.has(name)) return 'nested-key-write'
    if (name === 'style' && (key === null || styleKeys.has(key) || node !== strip(target))) return 'style-key-write'
    node = inner
    key = name
  }
}
const objectTarget = (node: ts.Expression): boolean => {
  const key = keyOf(strip(node))
  return key === 'style' || (typeof key === 'string' && NESTED.has(key))
}

interface Scan { hits: string[]; replaced: string[] }
function scan(text: string, file = 'sample.ts'): Scan {
  const source = ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true, file.endsWith('.tsx') ? ts.ScriptKind.TSX : ts.ScriptKind.TS)
  const out: Scan = { hits: [], replaced: [] }
  const show = (node: ts.Node) => node.getText(source).replace(/\s+/g, ' ')
  const visit = (node: ts.Node): void => {
    let kind: string | undefined
    if (ts.isBinaryExpression(node) && node.operatorToken.kind >= ts.SyntaxKind.FirstAssignment && node.operatorToken.kind <= ts.SyntaxKind.LastAssignment) {
      kind = writeKind(node.left)
      if (!kind && keyOf(strip(node.left)) === 'style') out.replaced.push(show(node))
    } else if (ts.isDeleteExpression(node)) kind = writeKind(node.expression)
    else if ((ts.isPrefixUnaryExpression(node) || ts.isPostfixUnaryExpression(node)) && (node.operator === ts.SyntaxKind.PlusPlusToken || node.operator === ts.SyntaxKind.MinusMinusToken)) kind = writeKind(node.operand)
    else if (ts.isCallExpression(node) && node.arguments[0]) {
      const callee = strip(node.expression)
      if (ts.isPropertyAccessExpression(callee) && WRITERS.has(callee.name.text) && ts.isIdentifier(callee.expression) && callee.expression.text === 'Object' && objectTarget(node.arguments[0])) kind = 'style-object-write'
    }
    if (kind) out.hits.push(`${kind}: ${show(node)}`)
    ts.forEachChild(node, visit)
  }
  visit(source)
  return out
}

test('the scan catches each in-place edit form and allows reads and copies', () => {
  const bad = [
    'cell.style.bold = true', 'cell.style!.fillColor = "FF0000"', 'c.style.numFmtId += 1', 'cell.style.fontName ??= "Arial"', 'cell.style[key] = v', 'c.style.numFmtId++', '--c.style!.indent',
    'cell.style?.borders!.left = "thin"', 'cell.style.borders.left = "thin"', 'style.borders[side] = "thin"', 'out.borderColors.top = c', 'own.fontCleared.strike = true',
    'delete cell.style.underline', 'delete cell.style!.borders', 'delete style.borders[side]', 'delete own.borderColors.left', "delete cell['style']['underline']",
    'Object.assign(cell.style, patch)', 'Object.assign(cell.style!, { bold: true })', 'Object.assign(style.borders, b)', 'Object.defineProperty(cell.style, "bold", d)',
    // Across line breaks and with literal bracket access.
    'cell.style\n  .bold = true', "cell['style'].bold = true", 'Object.assign(\n  cell.style, patch)', 'cell["style"]["borders"].top = "thin"', '(cell.style as XlsxCellStyle).bold = true',
  ]
  for (const line of bad) expect(scan(line).hits, line).toHaveLength(1)
  const good = [
    'const bold = cell.style?.bold === true', 'if (cell.style.borders?.left !== undefined) x()', 'const next = { ...cell.style, bold: true }', 'cell.style = resolveXfStyle(styles, xf)',
    'out.borders = { ...base.borders }', 'el.style.top = "0"', 'el.style.cssText = HIDDEN', 'frame.style.width = "100%"', 'Object.assign(out, { bold: true })', 'const b = cell.style?.borders ?? {}',
    'style = { ...(style ?? { numFmtId: 0 }), fontSizePt: size }', 'if (a.style == b.style) x()', "const s = cell['style']", 'Object.assign({}, cell.style)',
  ]
  for (const line of good) expect(scan(line).hits, line).toEqual([])
  expect(scan('cell.style = resolveXfStyle(styles, xf)').replaced).toEqual(['cell.style = resolveXfStyle(styles, xf)'])
  expect(scan('if (cell.style === own) x()').replaced).toEqual([])
})

const scans = files.map((f) => [f, scan(readFileSync(join(repo, f), 'utf8'), f)] as const)

test('no source edits a style object in place', () => {
  const hits = scans.flatMap(([f, s]) => s.hits.map((h) => `${f} ${h}`))
  expect(hits).toEqual(REVIEWED)
})

test('whole-object style replacements are the reviewed ones', () => {
  const sites = scans.flatMap(([f, s]) => s.replaced.map((r) => `${f} ${r}`))
  expect(sites).toEqual(REPLACED)
})

// Reviewed hits that are not a parsed cell's style.
const REVIEWED = [
  // RTF: the reader's own table cell definitions, not an xlsx style.
  'src/rtf/parse.ts nested-key-write: this.cellDef().borders.top = borderStyle(param)',
  'src/rtf/parse.ts nested-key-write: this.cellDef().borders.left = borderStyle(param)',
  'src/rtf/parse.ts nested-key-write: this.cellDef().borders.bottom = borderStyle(param)',
  'src/rtf/parse.ts nested-key-write: this.cellDef().borders.right = borderStyle(param)',
  // resolveCfCellStyle: `out` is a spread copy whose borders and borderColors are copied first.
  'src/xlsx/cf/dxf.ts nested-key-write: delete out.borders[side]',
  'src/xlsx/cf/dxf.ts nested-key-write: delete out.borderColors[side]',
  'src/xlsx/cf/dxf.ts nested-key-write: out.borders[side] = String(style)',
  'src/xlsx/cf/dxf.ts nested-key-write: out.borderColors[side] = color(p[`${path}.color`])',
  'src/xlsx/cf/dxf.ts nested-key-write: out.borderColors[side] = color(p[`${path}.color`])',
  // applyDxf: `layer` is resolveRoleStyle's local accumulator.
  'src/xlsx/tableStyles/resolve.ts nested-key-write: layer.borders[side] = color ? { style: line.style, color } : { style: line.style }',
]
const REPLACED = [
  // A chart's style part, not a cell.
  'src/charts/styleParts.ts parts.style = style',
  // The one cell site: the xf's shared style under shareCellStyles, else the cell's own.
  'src/xlsx/parse.ts cell.style = cellStyles ? cellStyles[cell.styleIndex] ??= resolveXfStyle(styles, xf) : resolveXfStyle(styles, xf)',
  // An overview group's style index or 'mixed', not a cell.
  'src/xlsx/storage/overviewIndex.ts into.style = styleIndex',
  "src/xlsx/storage/overviewIndex.ts into.style = 'mixed'",
  'src/xlsx/storage/overviewIndex.ts into.style = from.style',
  "src/xlsx/storage/overviewIndex.ts into.style = 'mixed'",
]
