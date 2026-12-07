# Releasing

Two packages are published from this repository, each by its own workflow. Both run when a GitHub release is
published (or by hand from the Actions tab), and the release tag's prefix decides which one runs.

| Package | Release tag | Workflow | npm token secret |
| --- | --- | --- | --- |
| `officeview` | `v<version>` (for example `v0.9.1`) | `.github/workflows/publish.yml` | `NPM_TOKEN` |
| `@officeview/omml` | `omml-v<version>` (for example `omml-v0.1.0`) | `.github/workflows/publish-omml.yml` | `NPM_ORG_TOKEN` |

An `omml-v*` release does not run the officeview `publish` job, and a `v*` release does not run `publish-omml`.
Never commit a token; the secrets live in the repository settings.

## officeview

1. Bump `version` in `package.json` and merge that to `main`.
2. Create a GitHub release from the UI with a new tag `v<version>`. The tag must match `package.json`: the workflow
   fails with an error if it does not.
3. Watch the `publish` workflow. It skips the publish if that version is already on npm, and otherwise runs
   `npm publish --provenance --access public` (the `prepublishOnly` script runs `bun run build`).

A `v*` release does not publish `@officeview/omml`. officeview keeps bundling omml into its own `dist`, so an
officeview install never needs the omml package.

## @officeview/omml

The workspace folder `packages/omml` stays `private: true` and is never published. What is published is the
directory that `bun run build:omml` generates, `packages/omml/pack`.

1. In a PR, bump `version` in `packages/omml/package.json` and run `bun install`.
2. Before tagging, re-run `bun run build:omml` and re-sync the size table in `packages/omml/README.md` with the
   build's output (the table is updated by hand). Commit any README change in the same PR.
3. Merge to `main`.
4. Create a GitHub release on `main` with the tag `omml-v<version>`. The tag must match
   `packages/omml/package.json`: the workflow fails with an error if it does not.
5. Watch the `publish-omml` workflow. It typechecks and tests the package, builds `packages/omml/pack`, checks the
   tag, skips the publish if that version is already on npm, then smoke-tests the packed package
   (`bun run smoke:omml packages/omml/pack`) and only then runs
   `npm publish packages/omml/pack --provenance --access public`.
6. Check the result: `npm view @officeview/omml version`.

If the publish fails for authentication, fix the `NPM_ORG_TOKEN` repository secret and re-run the workflow.
