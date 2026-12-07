import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const srcDir = join(root, 'src')

function tsFiles(dir: string): string[] {
  return readdirSync(dir).flatMap(name => {
    const path = join(dir, name)
    return statSync(path).isDirectory() ? tsFiles(path) : path.endsWith('.ts') ? [path] : []
  })
}

interface Specifier {
  file: string
  spec: string
}

function relativeSpecifiers(): Specifier[] {
  const found: Specifier[] = []
  for (const file of tsFiles(srcDir)) {
    const text = readFileSync(file, 'utf8')
    const matches = text.matchAll(/\bfrom\s*['"]([^'"]+)['"]|\bimport\s*\(\s*['"]([^'"]+)['"]|^\s*import\s*['"]([^'"]+)['"]/gm)
    for (const m of matches) {
      const spec = m[1] ?? m[2] ?? m[3]
      if (spec.startsWith('.')) found.push({ file: relative(root, file), spec })
    }
  }
  return found
}

describe('node ESM specifiers', () => {
  it('every relative import in src names its .js file', () => {
    const specifiers = relativeSpecifiers()
    expect(specifiers.length).toBeGreaterThan(0)
    const offenders = specifiers.filter(s => !s.spec.endsWith('.js')).map(s => `${s.file}: ${s.spec}`)
    expect(offenders).toEqual([])
    const dangling = specifiers
      .filter(s => !existsSync(resolve(root, dirname(s.file), s.spec.replace(/\.js$/, '.ts'))))
      .map(s => `${s.file}: ${s.spec}`)
    expect(dangling).toEqual([])
  })
})
