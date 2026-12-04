import { readFileSync, readdirSync, statSync } from 'node:fs'
import { dirname, join, resolve, sep } from 'node:path'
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

describe('package boundary', () => {
  it('has no runtime dependencies', () => {
    const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
    expect(Object.keys(pkg.dependencies ?? {})).toEqual([])
    expect(Object.keys(pkg.peerDependencies ?? {})).toEqual([])
    expect(pkg.private).toBe(true)
  })

  it('src imports only relative paths', () => {
    const files = tsFiles(srcDir)
    expect(files.length).toBeGreaterThan(0)
    for (const file of files) {
      const text = readFileSync(file, 'utf8')
      const specifiers = [...text.matchAll(/\bfrom\s*['"]([^'"]+)['"]|\bimport\s*\(\s*['"]([^'"]+)['"]|^\s*import\s*['"]([^'"]+)['"]/gm)]
        .map(m => m[1] ?? m[2] ?? m[3])
      for (const spec of specifiers) {
        expect(spec.startsWith('./') || spec.startsWith('../'), `${file}: ${spec}`).toBe(true)
        const target = resolve(dirname(file), spec)
        expect(target === srcDir || target.startsWith(srcDir + sep), `${file}: ${spec} leaves src`).toBe(true)
      }
    }
  })
})
