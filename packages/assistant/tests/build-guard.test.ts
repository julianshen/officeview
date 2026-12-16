import { existsSync, mkdtempSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterEach, describe, expect, it } from 'vitest'
import { BUILD_MARKER, BUILD_MARKER_CONTENT, assertSafeOutDir } from '../scripts/build-package'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const repoRoot = resolve(packageDir, '../..')

const made: string[] = []
const scratch = (): string => {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'assistant-guard-')))
  made.push(dir)
  return dir
}
afterEach(() => {
  for (const dir of made.splice(0)) rmSync(dir, { recursive: true, force: true })
})

describe('assertSafeOutDir', () => {
  it('accepts the default packages/assistant/dist and a directory under os.tmpdir()', () => {
    expect(() => assertSafeOutDir(join(packageDir, 'dist'))).not.toThrow()
    expect(() => assertSafeOutDir(join(scratch(), 'pack'))).not.toThrow()
  })

  it('accepts an earlier build and refuses a non-empty directory without the marker', () => {
    const built = scratch()
    writeFileSync(join(built, BUILD_MARKER), BUILD_MARKER_CONTENT)
    writeFileSync(join(built, 'package.json'), '{}')
    expect(() => assertSafeOutDir(built)).not.toThrow()
    const other = scratch()
    writeFileSync(join(other, 'notes.txt'), 'mine')
    expect(() => assertSafeOutDir(other)).toThrow(/without the \.assistant-build marker/)
  })

  it("refuses the main library's src, the repo root, the package itself and its src", () => {
    expect(() => assertSafeOutDir(resolve(packageDir, '../../src/foo'))).toThrow(/refusing to build/)
    expect(() => assertSafeOutDir(join(repoRoot, 'src', 'components', 'x'))).toThrow(/refusing to build/)
    expect(() => assertSafeOutDir(repoRoot)).toThrow(/refusing to build/)
    expect(() => assertSafeOutDir(packageDir)).toThrow(/refusing to build/)
    expect(() => assertSafeOutDir(join(packageDir, 'src'))).toThrow(/refusing to build/)
    expect(() => assertSafeOutDir(join(packageDir, 'src', 'dist'))).toThrow(/refusing to build/)
    expect(() => assertSafeOutDir(tmpdir())).toThrow(/refusing to build/)
  })

  it('refuses a path under os.tmpdir() that is a symlink into the repo, by its real path', () => {
    const dir = scratch()
    const link = join(dir, 'link')
    symlinkSync(join(repoRoot, 'src'), link, 'dir')
    expect(() => assertSafeOutDir(join(link, 'foo'))).toThrow(new RegExp(`refusing to build into ${realpathSync(join(repoRoot, 'src')).replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')}`))
    expect(() => assertSafeOutDir(link)).toThrow(/refusing to build/)
  })

  it.skipIf(!existsSync(join(packageDir, 'SRC')))('refuses the package src spelled in another case on a case-insensitive disk', () => {
    expect(() => assertSafeOutDir(join(packageDir, 'SRC', 'newdir'))).toThrow(/refusing to build/)
    expect(() => assertSafeOutDir(join(packageDir, 'Src'))).toThrow(/refusing to build/)
  })
})
