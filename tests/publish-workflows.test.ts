// @vitest-environment node
/**
 * The two publish workflows share one release event. A `v*` release publishes officeview; an `omml-v*` release
 * publishes @officeview/omml. Each workflow's job guard keeps it out of the other's releases. These tests read the
 * workflow files as text (the repo has no YAML dependency).
 */
import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const read = (name: string): string => readFileSync(join(__dirname, '..', '.github', 'workflows', name), 'utf8')

const GUARD = "    if: github.event_name == 'workflow_dispatch' || !startsWith(github.event.release.tag_name, 'omml-v')\n"
// sha256 of .github/workflows/publish.yml at 18c1fc93, before the guard line was added:
//   git show 18c1fc93:.github/workflows/publish.yml | shasum -a 256
const PUBLISH_YML_AT_18C1FC93 = '8c1fbfc226256ea42f0f0fe73361ff139c710e97b2be8678e17a2ee5546832b3'

describe('publish-omml', () => {
  const text = read('publish-omml.yml')

  it('runs only for omml-v releases or by hand', () => {
    const jobIf = text.match(/^ {4}if: (.*)$/m)
    expect(jobIf).not.toBeNull()
    expect(jobIf![1]).toContain("startsWith(github.event.release.tag_name, 'omml-v')")
    expect(jobIf![1]).toContain("github.event_name == 'workflow_dispatch'")
  })

  it('checks the tag, skips a published version, smoke-tests before publishing', () => {
    expect(text).toContain('${TAG#omml-v}')
    expect(text).toContain('npm view "@officeview/omml@')
    expect(text).toContain('bun run smoke:omml')
    const publish = 'npm publish packages/omml/pack --provenance --access public'
    expect(text).toContain(publish)
    expect(text.indexOf('bun run smoke:omml')).toBeLessThan(text.indexOf(publish))
    expect(text).toContain('secrets.NPM_ORG_TOKEN')
    expect(text).not.toContain('secrets.NPM_TOKEN')
  })

  // The guards that stop an unreviewed ref or version from being published with the token.
  const publishAt = (): number => text.indexOf('npm publish packages/omml/pack')

  it('a manual run must be on main and name the version it publishes', () => {
    expect(text).toMatch(/workflow_dispatch:\n\s+inputs:\n\s+version:\n(?:\s+.*\n)*?\s+required: true/)
    expect(text).toMatch(/^\s+REF: \$\{\{ github\.ref \}\}$/m)
    expect(text).toMatch(/^\s+INPUT_VERSION: \$\{\{ inputs\.version \}\}$/m)
    expect(text).toContain('"$REF" != "refs/heads/main"')
    expect(text).toContain('"$INPUT_VERSION" != "$version"')
    // The input reaches the shell through env only, never interpolated into a run script.
    const interpolated = text.split('\n').filter(line => line.includes('inputs.version') && !/^\s+INPUT_VERSION: /.test(line))
    expect(interpolated.filter(line => !line.trimStart().startsWith('#'))).toEqual([])
    expect(text.indexOf('"$REF" != "refs/heads/main"')).toBeLessThan(publishAt())
    expect(text.indexOf('"$INPUT_VERSION" != "$version"')).toBeLessThan(publishAt())
  })

  it('a release must be on main and must not be a pre-release', () => {
    expect(text).toMatch(/fetch-depth: 0/)
    expect(text).toContain('git fetch origin main')
    expect(text).toContain('git merge-base --is-ancestor "$GITHUB_SHA" origin/main')
    expect(text).toMatch(/^\s+PRERELEASE: \$\{\{ github\.event\.release\.prerelease \}\}$/m)
    expect(text).toContain('"$PRERELEASE" = "true"')
    expect(text).toContain('::error::')
    expect(text.indexOf('git merge-base --is-ancestor')).toBeLessThan(publishAt())
    expect(text.indexOf('"$PRERELEASE" = "true"')).toBeLessThan(publishAt())
  })
})

describe('publish (officeview)', () => {
  const text = read('publish.yml')

  it("ignores omml releases", () => {
    expect(text).toContain("!startsWith(github.event.release.tag_name, 'omml-v')")
  })

  it('is otherwise unchanged', () => {
    expect(text.split(GUARD).length - 1).toBe(1)
    const without = text.replace(GUARD, '')
    expect(createHash('sha256').update(without).digest('hex')).toBe(PUBLISH_YML_AT_18C1FC93)
  })
})
