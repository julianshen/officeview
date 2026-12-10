// @vitest-environment node
/**
 * The published declarations never name `@officeview/omml` (bundled into officeview, never a dependency) or the Word math modules that import
 * it: a consumer's type-check must resolve every declaration reachable from the package's `types` entries.
 */
import { dirname, join, normalize, relative } from 'node:path'
import ts from 'typescript'
import { describe, expect, it } from 'vitest'

const root = join(__dirname, '..')
const src = join(root, 'src')
/** The `types` of each `exports` entry in package.json, as source files. */
const ENTRIES = ['index.ts', 'core-entry.ts', 'worker/office-worker.ts']
const FORBIDDEN = [/^@officeview\/omml(?:\/|$)/, /(?:^|\/)docx\/math-font$/, /(?:^|\/)docx\/omml$/]

/** Emits the declarations of the entries' program in memory, keyed by path relative to src (`.d.ts`). */
function declarations(): Map<string, string> {
  const config = ts.getParsedCommandLineOfConfigFile(join(root, 'tsconfig.build.json'), {}, { ...ts.sys, onUnRecoverableConfigFileDiagnostic: (d) => { throw new Error(ts.flattenDiagnosticMessageText(d.messageText, '\n')) } })!
  const options: ts.CompilerOptions = { ...config.options, noEmit: false, declaration: true, emitDeclarationOnly: true, outDir: '/out', rootDir: src, skipLibCheck: true }
  const program = ts.createProgram(ENTRIES.map(e => join(src, e)), options)
  const out = new Map<string, string>()
  program.emit(undefined, (file, text) => { out.set(normalize(relative('/out', file)).replace(/\\/g, '/'), text) }, undefined, true)
  return out
}

/** Every module specifier a declaration file names (`from '…'` and `import('…')`). */
const specifiers = (text: string) => [...text.matchAll(/\bfrom\s+['"]([^'"]+)['"]|\bimport\(\s*['"]([^'"]+)['"]\s*\)/g)].map(m => (m[1] ?? m[2])!)

describe('published declarations', () => {
  it('reach no @officeview/omml, docx/math-font or docx/omml from any types entry', () => {
    const files = declarations()
    const bad: string[] = []
    const seen = new Set<string>()
    const queue = ENTRIES.map(e => e.replace(/\.ts$/, '.d.ts'))
    for (const entry of queue) expect(files.has(entry), entry).toBe(true)
    while (queue.length) {
      const file = queue.pop()!
      if (seen.has(file)) continue
      seen.add(file)
      for (const spec of specifiers(files.get(file) ?? '')) {
        const resolved = spec.startsWith('.') ? normalize(join(dirname(file), spec)).replace(/\\/g, '/').replace(/\.js$/, '') : spec
        if (FORBIDDEN.some(r => r.test(resolved))) bad.push(`${file} -> ${spec}`)
        if (!spec.startsWith('.')) continue
        for (const candidate of [`${resolved}.d.ts`, `${resolved}/index.d.ts`]) if (files.has(candidate)) queue.push(candidate)
      }
    }
    expect(seen.size).toBeGreaterThan(10)
    expect(bad).toEqual([])
  }, 120_000)
})
