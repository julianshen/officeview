import { expect, test } from 'bun:test'
import { readdirSync, readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

// Large-open-speed B3: the strip serializes only parts an edit marked, so an unmarked edit would
// ship the part's original (hidden) bytes. Every edit to a Node's `attrs`, `children` or `text`
// therefore goes through tree.ts's marking helpers; this scan refuses a direct one anywhere else
// in the strip. Reads are allowed. Limits: it is a line scan, so an alias of the arrays
// (`const kids = n.children; kids.push(x)`), a write through a computed key on the node
// (`n['children'] = …`) or a mutation inside a helper defined outside these files is not seen.
const src = fileURLToPath(new URL('../src/', import.meta.url))
const files = ['policy.ts', ...readdirSync(`${src}policy`).filter((f) => f.endsWith('.ts') && f !== 'tree.ts').map((f) => `policy/${f}`)].sort()

// An assignment operator: `=`, `+=`, `??=`, `||=` … but not `==`, `===` or `=>`.
const assign = String.raw`\s*(?:\?\?|\|\||&&|\*\*|<<|>>>?|[-+*/%&|^])?=(?![=>])`
const patterns: Array<[string, RegExp]> = [
  ['attrs-assign', new RegExp(String.raw`\.attrs` + assign)],
  ['attrs-key-assign', new RegExp(String.raw`\.attrs\s*(?:\[[^\]]*\]|\.[\w$]+)` + assign)],
  ['attrs-delete', /\bdelete\s+[^;]*\.attrs\b/],
  ['attrs-assign-object', /Object\.(?:assign|defineProperty|defineProperties)\(\s*[\w$.!?]*\.attrs\b/],
  ['children-assign', new RegExp(String.raw`\.children` + assign)],
  ['children-index-assign', new RegExp(String.raw`\.children\s*(?:\[[^\]]*\]|\.length)` + assign)],
  ['children-mutate', /\.children\s*\.\s*(?:push|splice|pop|shift|unshift|sort|reverse|fill|copyWithin)\s*\(/],
  ['text-assign', new RegExp(String.raw`\.text` + assign)],
  ['text-delete', /\bdelete\s+[^;]*\.text\b/],
  // tree.ts's old unmarked `remove(root, target)`; the marking one is `removeDeep`.
  ['unmarked-remove', /(?<![\w$.])remove\s*\(/],
]

function scan(text: string): string[] {
  const hits: string[] = []
  text.split('\n').forEach((line, i) => { for (const [name, re] of patterns) if (re.test(line)) hits.push(`${i + 1}:${name}`) })
  return hits
}

test('the scan catches each edit form and allows reads', () => {
  const bad = [
    'n.attrs.k = "v"', 'n.attrs[key]=v', "delete node.attrs[key]", 'n.attrs = {}', 'n.attrs.k ??= "v"', 'Object.assign(n.attrs, x)',
    'n.children = []', 'row.children=row.children.filter(f)', 'n.children.push(x)', 'n.children.splice(0, 1)', 'n.children[0] = x', 'n.children.length = 0',
    'n.text = "x"', 'delete si.text', 'n.text += "x"', 'remove(wb, sheet)',
  ]
  for (const line of bad) expect(scan(line), line).not.toEqual([])
  const good = [
    "const id = n.attrs['r:id'] ?? attr(n, 'id')", 'if (n.attrs[k] === v) return', 'n.children.filter(f).forEach(g)', 'for (const c of n.children) visit(c)',
    'const t = n.text ?? ""', 'if (n.text !== undefined) x()', "child(p, 'x') ?? {name:'',attrs:{},children:[]}", 'n.children.map(c => c.text)', 'removeDeep(ctx, part, wb, sheet)', 'set.remove(x)',
  ]
  for (const line of good) expect(scan(line), line).toEqual([])
})

test('the strip edits Nodes only through the tree.ts helpers', () => {
  const hits = files.flatMap((f) => scan(readFileSync(`${src}${f}`, 'utf8')).map((h) => `${f}:${h}`))
  // Before B3 this scan listed 17 direct edits (policy.ts 68, 71; docx.ts 41; pptx.ts 58, 71;
  // visibility-scan.ts 25; xlsx.ts 29, 39, 40, 68, 78, 120 twice, 121, 122, 140 twice). All now go
  // through tree.ts's marking helpers.
  expect(hits).toEqual([])
})
