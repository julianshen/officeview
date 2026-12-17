import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { bundleImports, codeOf, coreBundleProblems, coreEntryTarget, uiBundleProblems } from '../scripts/build-package'

const src = join(resolve(dirname(fileURLToPath(import.meta.url)), '..'), 'src')

const marker = (path: string) => `// packages/assistant/src/${path}`

/** A UI bundle shaped like Bun's output: module markers, top-level imports and code. */
const GOOD = [
  marker('ui/session.ts'),
  'import { createDocumentTools } from "./index.js";',
  marker('watch.ts'),
  'var NO_HANDLE = Symbol("no-viewer");',
  marker('run.ts'),
  'function movesView(name) { return name === "go_to"; }',
  marker('ui/OfficeAssistant.tsx'),
  'import { useRef } from "react";',
  'import { jsx, jsxs } from "react/jsx-runtime";',
  'function OfficeAssistant() { return jsx("div", {}); }',
  'export { OfficeAssistant, createDocumentTools };',
].join('\n')

const withLine = (line: string) => `${GOOD}\n${line}\n`

describe('uiBundleProblems', () => {
  it('accepts a bundle that imports only ./index.js, react and react/jsx-runtime', () => {
    expect(uiBundleProblems(GOOD)).toEqual([])
    expect(bundleImports(GOOD)).toEqual(['./index.js', 'react', 'react/jsx-runtime'])
  })

  it.each([
    ['a side-effect import', 'import "x";', /for its side effects/],
    ['a dynamic import', 'const later = () => import("x");', /dynamically/],
    ['a re-export', 'export * from "react";', /re-exports/],
    ['the development JSX runtime', 'jsxDEV("div", {});', /development JSX runtime/],
    ['a defined engine function', 'function createRun() {}', /defines createRun/],
    ['a defined engine table', 'var HANDLERS = {};', /defines HANDLERS/],
    ['an import of react-dom/client', 'import { createRoot } from "react-dom/client";', /imports react-dom\/client/],
    ['an import of officeview', 'import { OfficeFile } from "officeview";', /imports officeview/],
    ['a require', 'const x = require("x");', /dynamically/],
  ])('refuses %s', (_name, line, problem) => {
    const problems = uiBundleProblems(withLine(line))
    expect(problems.some(p => problem.test(p)), problems.join('; ')).toBe(true)
  })

  it('accepts an import of react-dom (the in-show callout is a portal)', () => {
    expect(uiBundleProblems(withLine('import { createPortal } from "react-dom";'))).toEqual([])
  })

  it('refuses a bundle that does not import the core entry', () => {
    const problems = uiBundleProblems(GOOD.replace('import { createDocumentTools } from "./index.js";\n', ''))
    expect(problems.some(p => /does not import the core entry/.test(p)), problems.join('; ')).toBe(true)
  })

  it.each([
    'definitions.ts', 'limits.ts', 'queue.ts', 'validate.ts', 'index.ts',
    'tools/cells.ts', 'tools/locate.ts', 'tools/messages.ts', 'tools/navigate.ts', 'tools/outline.ts', 'tools/search.ts', 'tools/text.ts',
  ])('refuses the engine module %s', (module) => {
    const problems = uiBundleProblems(withLine(`${marker(module)}\nvar x = 1;`))
    expect(problems.some(p => p.includes(`packages/assistant/src/${module}`)), problems.join('; ')).toBe(true)
  })

  it('accepts the core helpers the UI uses directly', () => {
    const helpers = ['watch.ts', 'errors.ts', 'run.ts', 'tools/cut.ts', 'tools/slideshow.ts'].map(m => `${marker(m)}\nvar x = 1;`).join('\n')
    expect(uiBundleProblems(withLine(helpers))).toEqual([])
  })

  it('ignores import-like text in comments, strings, templates and regular expressions', () => {
    const lines = [
      '// see import("x") and from "y"',
      '/* require("z"); export * from "w"; jsxDEV */',
      'var a = \'import("x") from "y" jsxDEV\';',
      'var b = "function createRun() {}";',
      'var c = `import "x" ${1 + 1} from "y"`;',
      'var d = /from "x"|import\\(/g;',
      'var e = 4 / 2 / 1;',
    ]
    expect(uiBundleProblems(withLine(lines.join('\n')))).toEqual([])
  })
})

describe('coreBundleProblems', () => {
  it('accepts a bundle with no imports, also when strings mention them', () => {
    expect(coreBundleProblems('var a = "import(x) from \\"y\\"";\nfunction createDocumentTools() {}\nexport { createDocumentTools };')).toEqual([])
  })

  it.each([
    'import { a } from "x";',
    'import "x";',
    'const later = () => import("x");',
    'export * from "x";',
    'const x = require("x");',
  ])('refuses %s', (line) => {
    expect(coreBundleProblems(`function f() {}\n${line}\n`).length).toBeGreaterThan(0)
  })
})

describe('codeOf', () => {
  it('blanks strings, comments and regular expressions and keeps the strings', () => {
    const { code, strings } = codeOf('import { a } from "./x.js"; // from "y"\nvar r = /"/; var s = \'q\';')
    expect(code).not.toMatch(/\/\/|"y"|\/"\//)
    expect(strings).toEqual(['./x.js', 'q'])
    expect(bundleImports('import { a } from "./x.js"; // from "y"')).toEqual(['./x.js'])
  })
})

describe('coreEntryTarget', () => {
  it('rewrites only an import of the core entry', () => {
    expect(coreEntryTarget('../index', join(src, 'ui', 'session.ts'))).toBe('./index.js')
    expect(coreEntryTarget('../index.ts', join(src, 'ui', 'session.ts'))).toBe('./index.js')
    expect(coreEntryTarget('./index', join(src, 'run.ts'))).toBe('./index.js')
  })

  it('leaves ./tools/index, ./ui/index and the UI entry alone', () => {
    expect(coreEntryTarget('./tools/index', join(src, 'run.ts'))).toBeUndefined()
    expect(coreEntryTarget('./ui/index', join(src, 'index.ts'))).toBeUndefined()
    expect(coreEntryTarget('./index', join(src, 'ui', 'OfficeAssistant.tsx'))).toBeUndefined()
    expect(coreEntryTarget('react', join(src, 'ui', 'session.ts'))).toBeUndefined()
  })
})
