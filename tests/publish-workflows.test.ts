// @vitest-environment node
/**
 * The three publish workflows share one release event. A `v*` release publishes officeview, an `omml-v*` release
 * @officeview/omml and an `assistant-v*` release @officeview/assistant. Each workflow's job guard keeps it out of the
 * others' releases. These tests read the workflow files as text (the repo has no YAML dependency).
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const read = (name: string): string => readFileSync(join(__dirname, '..', '.github', 'workflows', name), 'utf8')

const GUARD = "    if: github.event_name == 'workflow_dispatch' || (!startsWith(github.event.release.tag_name, 'omml-v') && !startsWith(github.event.release.tag_name, 'assistant-v'))\n"

const indentOf = (line: string): number => line.length - line.trimStart().length

/** Trimmed lines nested under `on.workflow_dispatch.inputs.version`; empty when the input is absent. Linear scan. */
const dispatchVersionInputLines = (text: string): string[] => {
  const lines = text.split('\n')
  const at = (key: string, from: number, parentIndent: number): number => {
    for (let i = from; i < lines.length; i++) {
      if (lines[i].trim() === '' || lines[i].trimStart().startsWith('#')) continue
      if (indentOf(lines[i]) <= parentIndent) return -1
      if (lines[i].trim() === key) return i
    }
    return -1
  }
  const dispatch = lines.findIndex(line => line === '  workflow_dispatch:')
  if (dispatch < 0) return []
  const inputs = at('inputs:', dispatch + 1, indentOf(lines[dispatch]))
  if (inputs < 0) return []
  const version = at('version:', inputs + 1, indentOf(lines[inputs]))
  if (version < 0) return []
  const body: string[] = []
  for (let i = version + 1; i < lines.length; i++) {
    if (lines[i].trim() === '') continue
    if (indentOf(lines[i]) <= indentOf(lines[version])) break
    body.push(lines[i].trim())
  }
  return body
}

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
  })

  // The guards that stop an unreviewed ref or version from being published.
  const publishAt = (): number => text.indexOf('npm publish packages/omml/pack')

  it('a manual run must be on main and name the version it publishes', () => {
    expect(dispatchVersionInputLines(text)).toContain('required: true')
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

  it('the version-input check notices a missing `required: true`', () => {
    const without = text.replace(/^ {8}required: true\n/m, '')
    expect(without).not.toBe(text)
    expect(dispatchVersionInputLines(without)).not.toContain('required: true')
    expect(dispatchVersionInputLines(without)).toContain('type: string')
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

  it('ignores omml and assistant releases', () => {
    expect(text).toContain("!startsWith(github.event.release.tag_name, 'omml-v')")
    expect(text).toContain("!startsWith(github.event.release.tag_name, 'assistant-v')")
  })

  // Owner-approved 2026-12-07: this test used to pin publish.yml byte for byte (apart from the omml guard line). It now
  // pins what matters, so the release-ref guard below could be added.
  it('keeps the tag check and the already-published skip, and publishes with no npm token', () => {
    expect(text.split(GUARD).length - 1).toBe(1)
    expect(text).toContain('${TAG#v}')
    expect(text).toContain('npm view "officeview@$version"')
    expect(text).not.toContain('NODE_AUTH_TOKEN')
    expect(text).not.toContain('secrets.')
    expect(text).toContain('npm publish "$1" --provenance --access public --ignore-scripts')
  })

  // Owner choice 2026-12-10 (option B): officeview publishes through npm trusted publishing, like publish-omml.yml,
  // after the NPM_TOKEN publish of v0.12.0 was refused.
  it('splits a credential-free build job from a publish job that only runs npm through OIDC', () => {
    const build = jobText(text, 'build'), publish = jobText(text, 'publish')
    expect(build).toContain('bun install --frozen-lockfile')
    expect(build).toContain('bun run build')
    expect(build).toContain('npm pack --ignore-scripts')
    expect(build).not.toContain('id-token')
    expect(build).not.toContain('npm publish')
    expect(publish).toMatch(/^ {4}needs: build$/m)
    expect(publish).toMatch(/^ {4}if: needs\.build\.outputs\.skip != 'true'$/m)
    expect(publish).toMatch(/^\s+id-token: write\b/m)
    expect(publish).toContain('uses: actions/download-artifact@')
    expect(publish).toMatch(/npm install --global npm@11\.\d+\.\d+$/m)
    expect(publish).not.toContain('actions/checkout')
    expect(publish).not.toMatch(/run: bun/)
  })

  // Run 48609410303: npm read `pack/officeview-0.12.0.tgz` as the GitHub shorthand `pack/officeview-0.12.0.tgz` and ran
  // `git ls-remote`. A tarball is only taken as a file when its path starts with `./`, `../` or `/`.
  it('hands npm publish the tarball as an explicit ./ path, not a user/repo shorthand', () => {
    const glob = jobText(text, 'publish').match(/^\s+set -- (\S+)$/m)
    expect(glob).not.toBeNull()
    expect(glob![1]).toBe('./pack/officeview-*.tgz')
  })

  it('publishes only from main: a manual run must be on main and a release commit must be on main', () => {
    const publishAt = text.indexOf('npm publish "$1" --provenance')
    expect(publishAt).toBeGreaterThan(0)
    expect(text).toMatch(/fetch-depth: 0/)
    expect(text).toMatch(/^\s+REF: \$\{\{ github\.ref \}\}$/m)
    expect(text).toContain('"$REF" != "refs/heads/main"')
    expect(text).toContain('git fetch origin main')
    expect(text).toContain('git merge-base --is-ancestor "$GITHUB_SHA" origin/main')
    expect(text.indexOf('"$REF" != "refs/heads/main"')).toBeLessThan(publishAt)
    expect(text.indexOf('git merge-base --is-ancestor')).toBeLessThan(publishAt)
    expect(text.indexOf('"$REF" != "refs/heads/main"')).toBeLessThan(text.indexOf('bun install --frozen-lockfile'))
  })
})

/** The text of one top-level job (`  <name>:` under `jobs:`) up to the next job or the end of the file. */
const jobText = (text: string, name: string): string => {
  const from = text.indexOf(`\n  ${name}:\n`)
  if (from < 0) return ''
  const rest = text.slice(from + 1)
  const next = rest.slice(1).search(/\n {2}[A-Za-z_][\w-]*:\n/)
  return next < 0 ? rest : rest.slice(0, next + 1)
}

/**
 * A scoped package's publish job trades its GitHub OIDC token for the npm credential, as publish.yml does. A registry
 * setting on setup-node would write an .npmrc with a placeholder token that hides a refused exchange.
 */
const expectTokenFreePublish = (text: string): void => {
  const publish = jobText(text, 'publish')
  expect(text).not.toContain('NODE_AUTH_TOKEN')
  expect(text).not.toContain('secrets.')
  expect(text).not.toContain('registry-url')
  expect(publish).toMatch(/^\s+id-token: write\b/m)
  expect(publish).toMatch(/npm install --global npm@11\.\d+\.\d+$/m)
}

describe('publish-omml publishes through npm trusted publishing', () => {
  const text = read('publish-omml.yml')
  const build = jobText(text, 'build'), publish = jobText(text, 'publish')

  it('publishes with no npm token and no registry setting', () => expectTokenFreePublish(text))

  it('splits a credential-free build job from the publish job', () => {
    expect(build).toContain('bun install --frozen-lockfile')
    expect(build).toContain('bun run smoke:omml packages/omml/pack')
    expect(build).not.toContain('id-token')
    expect(build).not.toContain('secrets.')
    expect(build).not.toContain('npm publish')
  })

  it('the publish job runs only npm: it needs the build, downloads its output and publishes it', () => {
    expect(publish).toMatch(/^ {4}needs: build$/m)
    expect(publish).toMatch(/^ {4}if: needs\.build\.outputs\.skip != 'true'$/m)
    expect(publish).toMatch(/^\s+id-token: write\b/m)
    expect(publish).toContain('uses: actions/download-artifact@')
    expect(publish).toContain('npm publish packages/omml/pack --provenance --access public')
    expect(publish).not.toContain('actions/checkout')
    expect(publish).not.toMatch(/run: bun/)
  })

  it('pins the exact npm (11.5.1 or later, for OIDC) before publishing', () => {
    const pin = publish.match(/npm install --global npm@(\d+)\.(\d+)\.(\d+)$/m)
    expect(pin).not.toBeNull()
    const [major, minor, patch] = pin!.slice(1).map(Number)
    expect(major > 11 || (major === 11 && (minor > 5 || (minor === 5 && patch >= 1)))).toBe(true)
    expect(publish.indexOf(pin![0])).toBeLessThan(publish.indexOf('npm publish packages/omml/pack'))
  })

  it('publishes without running any package script, with verbose logging that prints the OIDC exchange, and refuses a manifest that declares scripts', () => {
    expect(publish).toMatch(/npm publish packages\/omml\/pack --provenance --access public --ignore-scripts --loglevel verbose$/m)
    // Read as data (never through require(), which would run a .js reached through a symlink or a directory).
    expect(publish).not.toMatch(/require\(['"][^'"]*pack\/package\.json/)
    expect(publish).toContain('[ -f packages/omml/pack/package.json ] && [ ! -L packages/omml/pack/package.json ]')
    const refuse = publish.indexOf("JSON.parse(require('node:fs').readFileSync('packages/omml/pack/package.json', 'utf8'))")
    expect(refuse).toBeGreaterThan(publish.indexOf('uses: actions/download-artifact@'))
    expect(refuse).toBeLessThan(publish.indexOf('npm publish packages/omml/pack'))
  })
})

// Run 48708402638: setup-node's registry-url wrote an .npmrc with a placeholder token; npm fell back to it when the OIDC
// exchange was refused, so the run ended in a 404 on PUT with no reason given.
describe('publish (officeview) shows why a trusted-publishing login is refused', () => {
  const publish = jobText(read('publish.yml'), 'publish')

  it('sets up Node without a registry-url, so no placeholder token is written', () => {
    expect(publish).toContain('uses: actions/setup-node@')
    expect(publish).not.toMatch(/registry-url/)
  })

  it('publishes with verbose logging, which prints the OIDC exchange', () => {
    expect(publish).toMatch(/npm publish "\$1" --provenance --access public --ignore-scripts --loglevel verbose$/m)
  })
})

describe('publish-assistant', () => {
  const text = read('publish-assistant.yml')
  const build = jobText(text, 'build'), publish = jobText(text, 'publish')
  const publishCommand = 'npm publish packages/assistant/dist --provenance --access public --ignore-scripts --loglevel verbose'

  it('runs only for a published assistant-v release: no manual run, no push or pull_request trigger', () => {
    const on = text.slice(text.indexOf('\non:\n'), text.indexOf('\nconcurrency:'))
    expect(on).toContain('  release:\n    types: [published]')
    expect(on).not.toMatch(/workflow_dispatch|push|pull_request|schedule/)
    expect(build).toMatch(/^ {4}if: github\.event_name == 'release' && startsWith\(github\.event\.release\.tag_name, 'assistant-v'\)$/m)
  })

  it('checks the release, the tag and the npm version, and smoke-tests before publishing', () => {
    expect(build).toContain('"$PRERELEASE" = "true"')
    expect(build).toContain('git merge-base --is-ancestor "$GITHUB_SHA" origin/main')
    expect(build).toContain('${TAG#assistant-v}')
    expect(build).toContain('npm view "@officeview/assistant@')
    expect(build).toContain('bun run smoke:assistant packages/assistant/dist')
    expect(build).not.toContain('secrets.')
    expect(build).not.toContain('id-token')
    expect(build).not.toContain('npm publish')
  })

  it('publishes with no npm token and no registry setting', () => expectTokenFreePublish(text))

  it('the publish job only downloads the build and publishes it without scripts, with verbose logging', () => {
    expect(publish).toMatch(/^ {4}needs: build$/m)
    expect(publish).toMatch(/^\s+id-token: write\b/m)
    expect(publish).not.toContain('actions/checkout')
    expect(publish).not.toMatch(/run: bun/)
    expect(publish).toContain("JSON.parse(require('node:fs').readFileSync('packages/assistant/dist/package.json', 'utf8'))")
    expect(publish).toMatch(new RegExp(`${publishCommand.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')}$`, 'm'))
  })
})
