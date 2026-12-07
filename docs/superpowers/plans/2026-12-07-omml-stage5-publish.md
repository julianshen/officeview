# @officeview/omml stage 5: publish the package — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** `@officeview/omml` can be published to npm as a working ESM package: JavaScript, type declarations, and the bundled STIX Two Math font. It is released by its own `omml-v*` GitHub release, and a real install is smoke-tested before every publish.

**Architecture:**
- **Workspace manifest unchanged:** the workspace keeps consuming the package from source (`packages/omml/package.json` exports `./src/*.ts`, `private: true`), so officeview, the server and every test are untouched.
- **Separate publish directory:** a build script writes a self-contained publish directory, `packages/omml/pack/`. It holds `dist/` (tsc output: `.js` and `.d.ts`), `fonts/`, `README.md`, `LICENSE`, and a generated `package.json` whose exports point at `dist/`.
- **Smoke test:** a script packs that directory with `npm pack`, installs the tarball into a temporary consumer outside the repo, and uses it from Node, TypeScript and Vite.
- **Release workflow:** `publish-omml.yml` runs the smoke test, then `npm publish pack/`. The existing `publish.yml` ignores `omml-v*` releases.

**Tech Stack:** TypeScript 5.9 (tsc emit), Bun 1.4.5 scripts, npm pack/publish, Vite 7 (consumer smoke), GitHub Actions.

**Spec:** `docs/superpowers/specs/2026-12-02-omml-equations-design.md` (stage 5: "README, versioning and the release workflow for the second package").

## Global Constraints
- The package has no runtime dependencies, uses no React, and does no DOM work beyond the `CanvasRenderingContext2D` it is given. It runs in a worker (`OffscreenCanvas`) and headless (spec G1).
- **Font licence:** the OFL licence file ships with the package, and provenance is recorded (`fonts/PROVENANCE.json`). The package size and the bundled font's size are reported. The font is loadable lazily behind its own subpath, `@officeview/omml/stix-two-math` (spec Constraints, Font delivery).
- **officeview keeps bundling omml (owner ruling, PR #143):**
  - It stays a `devDependency` with `workspace:*`.
  - `vite.config.ts` and the root `package.json` dependency lists do not change.
  - `tests/omml-library-external.test.ts` must keep passing untouched.
  - This supersedes the spec's "officeview lists it as a normal runtime dependency … released together by `publish.yml`".
- **Names and versions:**
  - Package name `@officeview/omml`, first version `0.1.0`, published `--access public` with `--provenance`.
  - Release tag format `omml-v<version>`.
  - npm secret `NPM_ORG_TOKEN` (already set on the repo by the owner).
- **Licence:** `MIT` for the code, `OFL-1.1` for the font. The package `license` field is `(MIT AND OFL-1.1)`.
- **Target and type rules:**
  - The emitted JS targets ES2020 ESM, and Node ≥ 18 is the floor stated in the README.
  - `packages/omml/tsconfig.json` keeps `types: []` and `lib: ["ES2020"]`: no DOM or Node types in the package.
- **Repo rules:**
  - Existing test files are append-only, and goldens, limits and timeouts never change.
  - Commit by path, with no `commit -a`, amend, force or bare stash.
  - Before reporting, run `bun run typecheck:omml`, `bun run test:omml`, `npx tsc --noEmit` and `~/.claude/trust-kit/hooks/stop-gate.sh --all`.
- **Nothing is published by this plan.** The first real publish happens only after the owner merges and says to release; the steps are in "Release (owner-gated)" below.

## Review Focus
1. **A plain Node ESM consumer imports the installed package.** Extensionless relative imports in emitted JS crash Node ("Cannot find module"). Pinned by the Task 1 guard test and the Task 3 Node smoke test.
2. **The installed package locates its own font.** `stixTwoMathUrl()` must resolve to a file that exists inside the installed package, and `loadFont` must accept its bytes. Pinned by the Task 3 Node smoke test.
3. **A TypeScript consumer gets real types, not `any`.** This applies under both `moduleResolution: nodenext` and `bundler`. Pinned by the Task 3 type smoke test, including a misuse that must fail to compile.
4. **A bundler consumer ships the font.** A Vite build of a consumer that imports `@officeview/omml/stix-two-math` emits the `.otf` as an asset. Pinned by the Task 3 Vite smoke test.
5. **Releases fire only their own publish.** An officeview `v*` release must not publish omml, an `omml-v*` release must not run officeview's publish, and a version already on npm is skipped, not re-published. Pinned by the Task 4 workflow test.

---

### Task 1: Node-ready source (explicit `.js` relative imports)

**Files:**
- Modify: every file under `packages/omml/src/` with a relative import or export, 117 specifiers at `18c1fc93`.
- Create: `packages/omml/tests/esm-specifiers.test.ts`

**Interfaces:**
- Produces: every relative specifier in `packages/omml/src/**/*.ts` ends in `.js`. Task 2's tsc emit relies on this; tsc does not rewrite specifiers.

- [ ] **Step 1: Write the failing test** `packages/omml/tests/esm-specifiers.test.ts`, test `every relative import in src names its .js file`.
  - Walk `src/` and collect every `from '…'`, `import('…')` and `export … from '…'` specifier that starts with `.`.
  - Assert the list of offenders (`file: specifier`) is `[]` when each must end in `.js`.
  - Also assert that each `.js` specifier, with `.js` replaced by `.ts`, exists on disk, which catches typos.
- [ ] **Step 2: Run it.** `bun run test:omml -- tests/esm-specifiers.test.ts`. Expected: FAIL, with 117 offenders listed.
- [ ] **Step 3: Rewrite the specifiers.** `./parse` → `./parse.js`, and `./font` → `./font/index.js` only if the target is a directory. Leave `packages/omml/tests/` alone.
- [ ] **Step 4: Verify.** The test passes; `bun run typecheck:omml`, `bun run test:omml`, `npx tsc --noEmit` and `cd server && bun test test/omml*.test.ts` all pass. Vite, Bun and tsc's bundler resolution map `.js` to `.ts`.
- [ ] **Step 5: Commit** `packages/omml/src packages/omml/tests/esm-specifiers.test.ts`.

### Task 2: Build the publish directory (and the README)

**Files:**
- Create:
  - `packages/omml/tsconfig.build.json`
  - `packages/omml/scripts/build-package.ts`
  - `packages/omml/README.md`
  - `packages/omml/tests/build-package.test.ts`
- Modify:
  - `packages/omml/package.json` (version `0.1.0`)
  - root `package.json` (script `build:omml`)
  - `bun.lock` (the workspace version line, via `bun install`)
  - `.gitignore` (`packages/omml/pack/`)

**Interfaces:**
- Consumes: Task 1's `.js` specifiers.
- Produces:
  - `buildPackage(outDir: string): Promise<{ files: string[]; bytes: number; fontBytes: number }>`, exported from `scripts/build-package.ts`.
  - When run directly (`bun packages/omml/scripts/build-package.ts [outDir]`), it builds into `packages/omml/pack` by default and prints the file count and sizes.
  - Root script `"build:omml": "bun packages/omml/scripts/build-package.ts"`.

**Layout of `outDir`, exact:**
- `package.json` — generated:
  - Taken from the workspace manifest: `name` and `version`.
  - `"type": "module"`, `"license": "(MIT AND OFL-1.1)"`, `"sideEffects": false`.
  - `"repository": { "type": "git", "url": "git+https://github.com/julianshen/officeview.git", "directory": "packages/omml" }`, plus `homepage` and `bugs` copied from the root `package.json`.
  - `"engines": { "node": ">=18" }`, a `"description"` and `"keywords": ["omml", "office-math", "equations", "canvas", "math", "docx", "pptx", "xlsx"]`.
  - `"exports"`: `"."` → `{ "types": "./dist/index.d.ts", "import": "./dist/index.js" }`, `"./stix-two-math"` → `{ "types": "./dist/stix.d.ts", "import": "./dist/stix.js" }`, and `"./package.json"`.
  - `"files": ["dist", "fonts", "README.md", "LICENSE"]`.
  - No `private`, no `dependencies` and no `scripts`.
- `dist/**` — tsc output of `src` (`.js` and `.d.ts`; no `env.d.ts` output and no source maps).
- `fonts/STIXTwoMath-Regular.otf`, `fonts/OFL.txt`, `fonts/PROVENANCE.json` — copied byte-identical. `dist/stix.js` reaches the font as `../fonts/…`, the same relative path as `src/stix.ts`.
- `README.md` (from `packages/omml/README.md`) and `LICENSE` (the repo root's MIT file).

**Settings and README:**
- `tsconfig.build.json` extends `./tsconfig.json` with `noEmit: false`, `declaration: true`, `rootDir: "src"`, `outDir` set by the script (`--outDir`), and `include: ["src"]`.
- `README.md` sections, in order:
  - what it is (OMML → canvas, no dependencies, worker-safe);
  - install;
  - quick start: `parse(xmlString)` → `layout(tree, { font, fontSizePt })` → `draw(ctx, box, x, baselineY)`, with `loadFont(bytes)` and the font fetched from `stixTwoMathUrl()` in the browser or read from disk in Node;
  - API table: `parse`, `layout`, `draw`, `toLinearText`, `loadFont`, `parseMathSettings`, `OMML_LIMITS`, `LAYOUT_LIMITS`;
  - refusals and limits (every function returns a refusal object instead of throwing on bad input);
  - using another math font (any OpenType font with a MATH table and CFF outlines);
  - licence (code MIT; font OFL-1.1, with `fonts/OFL.txt` and provenance);
  - the size table: package size and font size, filled in from the build output.

**Steps:**
- [ ] **Step 1: Write the failing test** `packages/omml/tests/build-package.test.ts`. Use a temporary `outDir`, call `buildPackage` once in `beforeAll`, and allow a generous timeout because tsc is slow.
  - `the publish manifest is public, dependency-free and points at dist`: `private` is undefined; `dependencies`, `devDependencies` and `scripts` are undefined; `version` is `'0.1.0'`; `license` is `'(MIT AND OFL-1.1)'`; the exports equal the object above.
  - `every exported file exists`: each `types` and `import` path is a file in `outDir`.
  - `the package holds exactly the published files`: the sorted relative file list contains no path under `src/`, `tests/`, `scripts/` or `node_modules/` and no `*.map`; it includes `fonts/OFL.txt`, `fonts/PROVENANCE.json`, `LICENSE`, `README.md`, `dist/index.js` and `dist/index.d.ts`.
  - `the font is byte-identical and its provenance hash matches`: sha256 of `outDir/fonts/STIXTwoMath-Regular.otf` equals `PROVENANCE.json`'s `sha256` (`3a5f3f26…518e8c`).
  - `emitted JS imports only relative .js files`: no `import`/`export` specifier in `dist/**/*.js` lacks `.js` or names a bare package.
- [ ] **Step 2: Run it.** `bun run test:omml -- tests/build-package.test.ts`. Expected: FAIL, because `buildPackage` doesn't exist.
- [ ] **Step 3: Implement.**
  - Write `buildPackage`: clean `outDir`, run `tsc -p tsconfig.build.json --outDir <outDir>/dist`, copy the fonts, README and LICENSE, then write the manifest.
  - Set the workspace version to `0.1.0` and keep `private: true` in `packages/omml/package.json`, so the workspace folder itself can never be published.
  - Add the `build:omml` script and the `.gitignore` line, write the README, then run `bun install` and confirm `bun install --frozen-lockfile` is clean afterwards.
- [ ] **Step 4: Verify.**
  - The test passes, and `bun run build:omml` prints the file count, total bytes and font bytes. Put those numbers in the README size table.
  - Re-run `bun run test:omml`, `bun run typecheck:omml`, `npx tsc --noEmit`, and `npx vitest run tests/omml-library-external.test.ts tests/omml-public-types.test.ts` (unchanged and passing).
- [ ] **Step 5: Commit** the files above, and never `pack/`.

### Task 3: Smoke-test a real install (Node, TypeScript, Vite)

**Files:**
- Create: `packages/omml/scripts/smoke-pack.ts`
- Modify:
  - root `package.json` (script `smoke:omml`)
  - `.github/workflows/ci.yml` (a step after "Test the omml package")

**Interfaces:**
- Consumes: `buildPackage(outDir)` from Task 2.
- Produces: `bun packages/omml/scripts/smoke-pack.ts [packDir]` exits 0 only when every check passes, prints one line per check, and builds into a temporary directory when `packDir` is omitted. Root script: `"smoke:omml": "bun packages/omml/scripts/smoke-pack.ts"`.

**What it does:**
- Run `npm pack <packDir> --pack-destination <tmp>` and print the tarball's size.
- Create a consumer in a fresh temporary directory outside the repo, with `package.json` `{ "type": "module", "private": true }`.
- Run `npm install <tarball> --offline --no-audit --no-fund`. The package has no dependencies, so no network is needed.

**The four checks:**
1. **node** — a consumer `check.mjs` run with `node`:
   - imports `parse`, `layout`, `draw`, `loadFont` and `toLinearText` from `@officeview/omml`, and `stixTwoMathUrl` from `@officeview/omml/stix-two-math`;
   - asserts that `fileURLToPath(stixTwoMathUrl())` lies inside `node_modules/@officeview/omml/fonts/` and exists;
   - loads the font with `loadFont(readFileSync(...))` (not a refusal);
   - parses `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a+b</m:t></m:r></m:oMath>`;
   - asserts `toLinearText` is `'a+b'`;
   - lays it out at 12 pt and asserts the box width is greater than 0;
   - draws onto a recording object that implements the `MathCanvas` methods, and asserts that at least one `fill` was recorded.
2. **types** — two consumer files type-checked with the repo's `tsc` (`--noEmit --strict`, `--module nodenext --moduleResolution nodenext`, then again with `--module esnext --moduleResolution bundler`):
   - `good.ts` uses the API correctly and must compile;
   - `bad.ts` calls `layout('not a tree', {})` and must fail with a type error. This proves the types are real, not `any`.
3. **vite** — run `vite build` programmatically (the repo's `vite` package), with `root` set to the consumer and an `index.html` whose module imports `stixTwoMathUrl` and uses `.href`. Assert that the output contains an `.otf` asset of 838,652 bytes, whether emitted as a file or inlined; report which.
4. **files** — `npm pack --dry-run --json` lists no `src/`, `tests/` or `scripts/` path.

**Steps:**
- [ ] **Step 1: Write the smoke script first, with the checks as specified, and run it against a deliberately broken pack.** Build with Task 2's `buildPackage`, then delete `fonts/STIXTwoMath-Regular.otf` from the pack dir and run `bun packages/omml/scripts/smoke-pack.ts <thatDir>`. Expected: exit ≠ 0, with the node check failing on the missing font. This is the script's RED run.
- [ ] **Step 2: Run it against a good build.** `bun run smoke:omml`. Expected: four PASS lines and exit 0. Record the tarball size and the Vite asset mode.
- [ ] **Step 3: Add the CI step.** In `ci.yml`, after "Test the omml package", add:
  ```yaml
  - name: Smoke-test the packed omml package
    run: bun run smoke:omml
  ```
  The job already has node and bun. If it lacks `actions/setup-node`, add `actions/setup-node@v4` with `node-version: 22` before it.
- [ ] **Step 4: Verify.** `bun run smoke:omml` passes, and `~/.claude/trust-kit/hooks/stop-gate.sh --all` passes.
- [ ] **Step 5: Commit** `packages/omml/scripts/smoke-pack.ts`, `package.json` and `.github/workflows/ci.yml`.

### Task 4: The `omml-v*` release workflow

**Files:**
- Create:
  - `.github/workflows/publish-omml.yml`
  - `tests/publish-workflows.test.ts`
- Modify:
  - `.github/workflows/publish.yml` (job guard only)
  - `docs/releasing.md`: create it if missing, or append to it if the repo already documents releases elsewhere. Check `README.md` and `docs/` first and extend the existing place.

**Interfaces:**
- Consumes: `bun run build:omml` (Task 2) and `bun run smoke:omml <packDir>` (Task 3).

**`publish-omml.yml`:**
- Triggers on `release: types: [published]` and `workflow_dispatch`, with `concurrency: { group: publish-omml, cancel-in-progress: false }`.
- One job, `if: github.event_name == 'workflow_dispatch' || startsWith(github.event.release.tag_name, 'omml-v')`, with `permissions: { contents: read, id-token: write }` and a timeout of 20 minutes.
- Steps:
  - checkout;
  - bun 1.4.5 (pinned, like `publish.yml`);
  - `actions/setup-node@v4`, node 22, `registry-url: https://registry.npmjs.org`;
  - `bun install --frozen-lockfile`;
  - `bun run typecheck:omml`;
  - `bun run test:omml`;
  - `bun run build:omml` (into `packages/omml/pack`);
  - **tag check:** on a release, `${TAG#omml-v}` must equal `packages/omml/package.json`'s version, otherwise `::error::` and exit 1;
  - **skip if published:** `npm view "@officeview/omml@$version" version` succeeds → notice, `skip=true`;
  - `bun run smoke:omml packages/omml/pack`;
  - publish if not skipped: `npm publish packages/omml/pack --provenance --access public` with `NODE_AUTH_TOKEN: ${{ secrets.NPM_ORG_TOKEN }}`.
- It needs no system canvas libraries: the package has no node-canvas dependency, and the smoke test uses a recording canvas.

**`publish.yml`:** add `if: github.event_name == 'workflow_dispatch' || !startsWith(github.event.release.tag_name, 'omml-v')` to its `publish` job. Change nothing else.

**Steps:**
- [ ] **Step 1: Write the failing test** `tests/publish-workflows.test.ts`. It reads both files as text; there is no YAML dependency in the repo, so match lines with regexes.
  - `publish-omml runs only for omml-v releases or by hand`: the job `if:` contains `startsWith(github.event.release.tag_name, 'omml-v')`.
  - `publish-omml checks the tag, skips a published version, smoke-tests before publishing`:
    - the text contains `${TAG#omml-v}`, `npm view "@officeview/omml@`, `bun run smoke:omml` and `npm publish packages/omml/pack --provenance --access public`;
    - the smoke step's index in the file is lower than the publish step's;
    - the token is `secrets.NPM_ORG_TOKEN`, and `secrets.NPM_TOKEN` is absent.
  - `officeview's publish ignores omml releases`: `publish.yml` contains `!startsWith(github.event.release.tag_name, 'omml-v')`.
  - `publish.yml is otherwise unchanged`: the text with that one `if:` line removed hashes to the sha256 of `publish.yml` at `18c1fc93`. Compute the constant from `git show 18c1fc93:.github/workflows/publish.yml` once and write it into the test.
- [ ] **Step 2: Run it.** `npx vitest run tests/publish-workflows.test.ts`. Expected: FAIL, because `publish-omml.yml` is missing.
- [ ] **Step 3: Write the workflow and the guard as specified. Write the release doc**, covering:
  - bump `packages/omml/package.json` `version` (and `bun install`) in a PR;
  - merge;
  - create a GitHub release with tag `omml-v<version>` on `main`;
  - watch `publish-omml`;
  - check `npm view @officeview/omml version`.
  - It must also say that officeview releases (`v*`) don't publish omml, and that omml stays bundled in officeview.
- [ ] **Step 4: Verify.** The test passes. If `actionlint` is installed, run it on both workflows and report the result; it's not required. Run `~/.claude/trust-kit/hooks/stop-gate.sh --all`.
- [ ] **Step 5: Commit** the four files.

---

## Release (owner-gated, not a task)
After the PR merges and the owner says to release:
1. Create GitHub release `omml-v0.1.0` on `main`, with notes taken from the README summary and the size table.
2. Watch the `publish-omml` run until the smoke and publish steps succeed.
3. Run `npm view @officeview/omml version dist.tarball` (expect `0.1.0`), then install the published tarball into a scratch consumer and repeat the node check.
4. Confirm the officeview `publish` workflow was skipped for that release.

If the publish fails for authentication, the owner fixes `NPM_ORG_TOKEN`. Claude never handles the token.
