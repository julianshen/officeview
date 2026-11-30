import { expect, test } from 'bun:test'
import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

// Large-open-speed C3: `parseXlsx` gives every cell of one stylesheet xf the same `style` object
// (borders, borderColors and fontCleared included), so a write into one cell's style would
// repaint every cell sharing it. This scan refuses an in-place edit of a style anywhere in `src/`
// and `server/src/`; building a new style (`{ ...own, bold: true }`) and assigning a whole new
// object to `cell.style` are allowed. Limits: it is a line scan, so a write through an alias
// (`const s = cell.style; s.bold = true`), a destructured binding or a helper that edits its
// argument is not seen; `.style.<key>` counts only XlsxCellStyle's own keys (read from
// src/xlsx/types.ts) or a computed key, so DOM `el.style.top = …` writes stay out of it.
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
const styleKeys = [...body.slice(0, body.indexOf('\n}')).matchAll(/^ {2}([A-Za-z]\w*)\??:/gm)].map((m) => m[1]!)

// An assignment operator: `=`, `+=`, `??=`, `||=` … but not `==`, `===` or `=>`.
const assign = String.raw`\s*(?:\?\?|\|\||&&|\*\*|<<|>>>?|[-+*/%&|^])?=(?![=>])`
const nested = String.raw`(?:borders|borderColors|fontCleared)`
const key = String.raw`(?:!?\??\.(?:${styleKeys.join('|')})\b|!?\??\.?\[[^\]]*\])`
const patterns: Array<[string, RegExp]> = [
  ['style-key-assign', new RegExp(String.raw`\.style\s*${key}(?:\s*!?(?:\??\.[\w$]+|\??\.?\[[^\]]*\]))*` + assign)],
  ['nested-key-assign', new RegExp(String.raw`\.${nested}\s*!?(?:\??\.[\w$]+|\??\.?\[[^\]]*\])` + assign)],
  ['style-delete', new RegExp(String.raw`\bdelete\s+[^;]*\.(?:style\s*${key}|${nested}\s*!?(?:\??\.[\w$]+|\??\.?\[[^\]]*\]))`)],
  ['style-assign-object', new RegExp(String.raw`Object\.(?:assign|defineProperty|defineProperties|setPrototypeOf)\(\s*[\w$.!?()]*\.(?:style|${nested})\s*!?\s*[,)]`)],
]
// A whole new object for `cell.style`: allowed (it replaces the reference), but listed.
const replace = new RegExp(String.raw`\.style\s*(?:\?\?|\|\|)?=(?![=>])`)

function scan(text: string): string[] {
  const hits: string[] = []
  for (const line of text.split('\n')) for (const [name, re] of patterns) if (re.test(line)) hits.push(`${name}: ${line.trim()}`)
  return hits
}

test('the scan catches each in-place edit form and allows reads and copies', () => {
  const bad = [
    'cell.style.bold = true', 'cell.style!.fillColor = "FF0000"', 'c.style.numFmtId += 1', 'cell.style.fontName ??= "Arial"', 'cell.style[key] = v',
    'cell.style?.borders!.left = "thin"', 'cell.style.borders.left = "thin"', 'style.borders[side] = "thin"', 'out.borderColors.top = c', 'own.fontCleared.strike = true',
    'delete cell.style.underline', 'delete cell.style!.borders', 'delete style.borders[side]', 'delete own.borderColors.left',
    'Object.assign(cell.style, patch)', 'Object.assign(cell.style!, { bold: true })', 'Object.assign(style.borders, b)', 'Object.defineProperty(cell.style, "bold", d)',
  ]
  for (const line of bad) expect(scan(line), line).not.toEqual([])
  const good = [
    'const bold = cell.style?.bold === true', 'if (cell.style.borders?.left !== undefined) x()', 'const next = { ...cell.style, bold: true }', 'cell.style = resolveXfStyle(styles, xf)',
    'out.borders = { ...base.borders }', 'el.style.top = "0"', 'el.style.cssText = HIDDEN', 'frame.style.width = "100%"', 'Object.assign(out, { bold: true })', 'const b = cell.style?.borders ?? {}',
    'style = { ...(style ?? { numFmtId: 0 }), fontSizePt: size }', 'if (a.style == b.style) x()',
  ]
  for (const line of good) expect(scan(line), line).toEqual([])
  expect(replace.test('cell.style = resolveXfStyle(styles, xf)')).toBe(true)
  expect(replace.test('if (cell.style === own) x()')).toBe(false)
})

test('no source edits a style object in place', () => {
  const hits = files.flatMap((f) => scan(readFileSync(join(repo, f), 'utf8')).map((h) => `${f} ${h}`))
  // Reviewed hits that are not a parsed cell's style: DOM element styles, the RTF reader's own
  // cell definitions, and fresh copies a resolver builds and owns (cf/dxf.ts copies borders and
  // borderColors before editing them; tableStyles' `layer` is local).
  expect(hits).toEqual(REVIEWED)
})

test('whole-object style replacements are the reviewed ones', () => {
  const sites = files.flatMap((f) => readFileSync(join(repo, f), 'utf8').split('\n').filter((line) => replace.test(line)).map((line) => `${f} ${line.trim()}`))
  expect(sites).toEqual(REPLACED)
})

const REVIEWED = [
  // RTF: the reader's own table cell definitions, not an xlsx style.
  "src/rtf/parse.ts nested-key-assign: case 'clbrdrt': this.cellDef().borders.top = borderStyle(param); return",
  "src/rtf/parse.ts nested-key-assign: case 'clbrdrl': this.cellDef().borders.left = borderStyle(param); return",
  "src/rtf/parse.ts nested-key-assign: case 'clbrdrb': this.cellDef().borders.bottom = borderStyle(param); return",
  "src/rtf/parse.ts nested-key-assign: case 'clbrdrr': this.cellDef().borders.right = borderStyle(param); return",
  // resolveCfCellStyle: `out` is a spread copy whose borders and borderColors are copied first.
  "src/xlsx/cf/dxf.ts style-delete: if (style === null || style === 'none') { delete out.borders[side]; delete out.borderColors[side] }",
  "src/xlsx/cf/dxf.ts nested-key-assign: else { out.borders[side] = String(style); out.borderColors[side] = color(p[`${path}.color`]) }",
  "src/xlsx/cf/dxf.ts nested-key-assign: } else if (`${path}.color` in p) { out.borderColors ??= {}; out.borderColors[side] = color(p[`${path}.color`]) }",
  // applyDxf: `layer` is resolveRoleStyle's local accumulator.
  "src/xlsx/tableStyles/resolve.ts nested-key-assign: layer.borders[side] = color ? { style: line.style, color } : { style: line.style }",
]
const REPLACED = [
  // A chart's style part, not a cell.
  "src/charts/styleParts.ts if (stylePath) { const style = await extract(context, stylePath, root => stylePart(root, charge)); if (style) parts.style = style }",
  // The one cell site: the xf's shared style.
  "src/xlsx/parse.ts if (xf) cell.style = cellStyles[cell.styleIndex] ??= resolveXfStyle(styles, xf)",
  // An overview group's style index or 'mixed', not a cell.
  "src/xlsx/storage/overviewIndex.ts if (into.style === null) into.style = styleIndex",
  "src/xlsx/storage/overviewIndex.ts else if (into.style !== styleIndex) into.style = 'mixed'",
  "src/xlsx/storage/overviewIndex.ts if (into.style === null) into.style = from.style",
  "src/xlsx/storage/overviewIndex.ts else if (into.style !== from.style) into.style = 'mixed'",
]
