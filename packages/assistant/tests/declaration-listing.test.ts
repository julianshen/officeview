import { mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterEach, describe, expect, it } from 'vitest'
import { assertDeclarationsMatch, assertOnlyPackageSources, captureOutput } from '../scripts/build-package'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')

const made: string[] = []
afterEach(() => {
  for (const dir of made.splice(0)) rmSync(dir, { recursive: true, force: true })
})

/** A package src with the given files, and the listing tsc --listFilesOnly prints for it (library files first). */
function program(files: string[], others: string[] = []): { src: string; listing: string } {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'assistant-listing-')))
  made.push(root)
  const src = join(root, 'src')
  for (const file of files) {
    mkdirSync(dirname(join(src, file)), { recursive: true })
    writeFileSync(join(src, file), '')
  }
  const lib = ['/usr/lib/typescript/lib.d.ts', '/usr/lib/typescript/lib.dom.d.ts', join(root, 'officeview', 'index.d.ts')]
  return { src, listing: [...lib, ...files.map(file => join(src, file)), ...others].join('\n') + '\n' }
}

const FILES = ['index.ts', 'types.ts', 'tools/cut.ts', 'ui/index.ts', 'ui/OfficeAssistant.tsx', 'ui/Pencil.tsx', 'ui/ShowCallout.tsx', 'ui/StepLine.tsx']
const DECLARATIONS = ['index.d.ts', 'tools/cut.d.ts', 'types.d.ts', 'ui/OfficeAssistant.d.ts', 'ui/Pencil.d.ts', 'ui/ShowCallout.d.ts', 'ui/StepLine.d.ts', 'ui/index.d.ts']

describe('captureOutput', () => {
  const probe = (code: string) => captureOutput(process.execPath, ['-e', code], packageDir)

  it('gives the child files for stdout and stderr, not a pipe or socket that drops queued writes at exit', () => {
    const result = probe("const fs = require('node:fs'); process.stdout.write(`${fs.fstatSync(1).isFile()} ${fs.fstatSync(2).isFile()}`)")
    expect(result.status).toBe(0)
    expect(result.stdout).toBe('true true')
  })

  it('returns every line of a child that writes thousands of short lines and exits at once', () => {
    const result = probe("for (let i = 0; i < 3000; i++) process.stdout.write(`/home/runner/work/officeview/officeview/node_modules/x/file-${i}.d.ts\\n`); process.exit(0)")
    expect(result.status).toBe(0)
    expect(result.stdout.split('\n').filter(Boolean)).toHaveLength(3000)
  })

  it('returns stderr and the exit status of a failing child', () => {
    const result = probe("process.stderr.write('boom'); process.exit(3)")
    expect(result.status).toBe(3)
    expect(result.stderr).toBe('boom')
  })
})

describe('assertOnlyPackageSources', () => {
  it('names the declaration each source must write, .tsx included, ignoring library declarations', () => {
    const { src, listing } = program(FILES)
    expect(assertOnlyPackageSources(listing, src)).toEqual(DECLARATIONS)
  })

  it('refuses a source outside src, even one spelled through a symlinked or missing directory', () => {
    const { src, listing } = program(FILES, ['/etc/elsewhere/other.ts'])
    expect(() => assertOnlyPackageSources(listing, src)).toThrow(/reaches outside[^]*\/etc\/elsewhere\/other\.ts/)
  })

  it('refuses a listing cut off in the middle of its last line', () => {
    const { src, listing } = program(FILES)
    const cut = listing.trimEnd().slice(0, -'Callout.tsx'.length)
    expect(() => assertOnlyPackageSources(cut, src)).toThrow(/neither \.ts nor \.tsx/)
  })
})

describe('assertDeclarationsMatch', () => {
  it('accepts the declarations the sources must write, in any order', () => {
    expect(() => assertDeclarationsMatch(DECLARATIONS, [...DECLARATIONS].reverse())).not.toThrow()
  })

  it('names a listed source whose declaration tsc did not write', () => {
    expect(() => assertDeclarationsMatch(DECLARATIONS, DECLARATIONS.filter(file => file !== 'ui/Pencil.d.ts'))).toThrow(/listed sources with no declaration:\nui\/Pencil\.d\.ts/)
  })

  it('names the declarations written for sources the listing lacks, as when the listing lost its last lines (24 listed, 28 written)', () => {
    const { src, listing } = program(FILES)
    const lines = listing.trimEnd().split('\n')
    const cut = assertOnlyPackageSources(lines.slice(0, -4).join('\n'), src)
    expect(cut).toHaveLength(FILES.length - 4)
    expect(() => assertDeclarationsMatch(cut, DECLARATIONS)).toThrow(/expected 4 declaration files, tsc wrote 8[^]*declarations with no listed source:\nui\/OfficeAssistant\.d\.ts\nui\/Pencil\.d\.ts\nui\/ShowCallout\.d\.ts\nui\/StepLine\.d\.ts/)
  })

  it('refuses a swap that keeps the counts equal', () => {
    const swapped = DECLARATIONS.map(file => (file === 'types.d.ts' ? 'extra.d.ts' : file))
    expect(() => assertDeclarationsMatch(DECLARATIONS, swapped)).toThrow(/types\.d\.ts[^]*extra\.d\.ts/)
  })
})
