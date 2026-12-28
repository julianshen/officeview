// Separate library build: no shared chunks, dependencies or runtime loading.
import { build } from 'vite'
import { resolve } from 'node:path'
import ts from 'typescript'

const dir = resolve('src/worker/vba')
const allowed = new Set(['entry', 'strings', 'errors', 'sortFilter', 'calculateChain', 'rangeInputs', 'rangeGeometry', 'search', 'lookup', 'rounding', 'aggregate', 'tableRanges', 'arrays', 'collections', 'currency', 'dates', 'excel', 'lexer', 'parser', 'syntax', 'scalars', 'machine', 'program', 'wire'].map(m => resolve(dir, m + '.ts')))
allowed.add(resolve('src/core/worksheetMath.ts'))
const globals = new Set(('undefined Infinity ArrayBuffer DataView Int32Array Uint16Array Uint8Array Float64Array BigInt BigInt64Array ' +
  'Object Map Set Number String Math Error TextDecoder TextEncoder performance globalThis Reflect document').split(' '))
function audit(code) {
  const name = 'worker.js'
  const js = ts.createSourceFile(name, code, ts.ScriptTarget.Latest, true, ts.ScriptKind.JS)
  const compiler = ts.createProgram([name], { allowJs: true, noLib: true, types: [] }, {
    ...ts.createCompilerHost({}), getSourceFile: file => file === name ? js : undefined,
  })
  const symbols = compiler.getTypeChecker()
  function visit(node) {
    if (ts.isImportDeclaration(node) || node.kind === ts.SyntaxKind.ImportKeyword || ts.isExportDeclaration(node))
      throw Error('Macro worker cannot import or reexport code')
    if (ts.isIdentifier(node)) {
      const parent = node.parent
      const field = parent.name === node && (ts.isPropertyAccessExpression(parent) || ts.isPropertyAssignment(parent) || ts.isMethodDeclaration(parent))
      if (parent.label !== node && !field && !symbols.getSymbolAtLocation(node)?.declarations?.length && !globals.has(node.text))
        throw Error('Unexpected macro worker global ' + node.text)
    }
    ts.forEachChild(node, visit)
  }
  visit(js)
}
await build({
  configFile: false, publicDir: false,
  build: {
    target: 'es2020', emptyOutDir: false, minify: false,
    lib: { entry: resolve(dir, 'entry.ts'), formats: ['es'], fileName: () => 'officeview-vba.js' },
    rollupOptions: { plugins: [{
      name: 'verify-macro-worker',
      generateBundle(_, bundle) {
        const files = Object.values(bundle)
        if (files.length !== 1 || files[0].type !== 'chunk' || files[0].imports.length || files[0].dynamicImports.length ||
          Object.keys(files[0].modules).some(id => !allowed.has(id))) throw Error('Unexpected macro worker dependency')
        audit(files[0].code)
      },
    }] },
  },
})
