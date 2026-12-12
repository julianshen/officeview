# Releasing

Two packages are published from this repository, each by its own workflow. Both run when a GitHub release is
published (or by hand from the Actions tab), and the release tag's prefix decides which one runs.

| Package | Release tag | Workflow | npm credential |
| --- | --- | --- | --- |
| `officeview` | `v<version>` (for example `v0.9.1`) | `.github/workflows/publish.yml` | npm trusted publishing (OIDC); no token |
| `@officeview/omml` | `omml-v<version>` (for example `omml-v0.1.0`) | `.github/workflows/publish-omml.yml` | npm trusted publishing (OIDC); no token |

An `omml-v*` release does not run the officeview `publish` job, and a `v*` release does not run `publish-omml`.
Never commit a token; the secrets live in the repository settings.

## officeview

1. Bump `version` in `package.json` and merge that to `main`.
2. Create a GitHub release from the UI with a new tag `v<version>`. The tag must match `package.json`: the workflow
   fails with an error if it does not.
3. Watch the `publish` workflow. It publishes only `main`: a manual run must be on `main`, and a release's commit must
   be on `main`, or it fails before installing anything. It skips the publish if that version is already on npm. Otherwise
   its `build` job, which holds no credential, runs `bun run build` and `npm pack`, and its `publish` job downloads that
   tarball and runs `npm publish <tarball> --provenance --access public --ignore-scripts` through npm trusted
   publishing. npmjs.com must list this repository and `publish.yml` as a trusted publisher of `officeview`.
   If a release's publish failed, fix the cause and start the workflow by hand on `main` (Actions → publish → Run
   workflow): it checks the version is not on npm yet and publishes it.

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
   `npm publish packages/omml/pack --provenance --access public --ignore-scripts --loglevel verbose`.
6. Check the result: `npm view @officeview/omml version`.

Guards in `publish-omml`, all checked before anything is published:

- A release must not be a GitHub pre-release (pre-releases are not supported yet, because they would publish to the
  `latest` dist-tag), and its commit must be on `main`.
- A manual run (Actions tab, "Run workflow") must be started on `main` and needs the required `version` input, which
  must equal `version` in `packages/omml/package.json`. A run from any other branch, or with a different version,
  fails with an error. A manual run skips the tag check, so the input is what states the intent.
- Cut one omml release at a time. Runs queue behind each other (`concurrency`), but GitHub keeps only one waiting run,
  so a third release published while one runs and one waits replaces the waiting one. Wait for the `publish-omml` run
  to finish before publishing the next release.

`@officeview/omml` publishes through npm trusted publishing: npmjs.com trusts `julianshen/officeview`'s
`publish-omml.yml`, and the job (with `id-token: write` and npm 11.5.1 or later) trades its GitHub OIDC token for the
publish credential. No long-lived token is needed, and the workflow passes no token at all: if the OIDC exchange is
refused the run fails loudly instead of silently publishing as a user (that is how 0.1.1-0.2.0 went out, through the
`NPM_ORG_TOKEN` fallback that issue #164 removed). Delete the `NPM_ORG_TOKEN` repository secret once a release has
published through trusted publishing. If a publish fails for
authentication, check the Trusted Publisher settings on the package's npm page (repository and workflow file name
must match exactly) and re-run the workflow.

To tell which credential a publish used, look at the version's publisher on npm: a trusted publish is listed as
"GitHub Actions", a token publish as the token owner's npm account. `0.1.1`-`0.2.0` are all listed under the owner's
account, so they went through the `NPM_ORG_TOKEN` fallback; keep the secret until a release shows "GitHub
Actions".

## What the on-main checks do and don't protect against

The on-main checks in both workflows stop mistakes: a release cut from the wrong branch, or a manual run on a feature
branch. They are not a boundary against someone with write access. A release runs the workflow file from its own tagged
commit, so whoever can push that commit can also edit the check away, or point a confusingly named ref such as a tag
`origin/main` at their own commit. Enforcing "only main" against such a person takes repository settings.

The **Release tags** tag ruleset (repository settings → Rules → Rulesets) is in place since 2026-12-08: only
repository admins can create, move or delete tags matching `v*`, `omml-v*` or `origin/*`. Admins bypass it, so the
owner's releases work as before. The protected environment below is still open.

## Follow-ups (owner-side hardening, not done yet)

- Optionally, run the publish jobs in a protected GitHub environment that allows only `main` and those tags, with a
  required reviewer, and bind npm's trusted publisher for `@officeview/omml` to that environment.
- Delete the `NPM_ORG_TOKEN` repository secret once a release has published through trusted publishing (its npm
  publisher reads "GitHub Actions"). The fallback in `publish-omml.yml` is already gone.
- Delete the `NPM_TOKEN` repository secret: `publish.yml` no longer reads it.
