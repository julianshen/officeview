# Chinese, Japanese and Korean fonts on the server: validation

Design: `docs/superpowers/specs/2026-12-29-server-cjk-fonts-design.md`.

## Font order and language (Task 0, 2026-12-29)

Debian containers (`oven/bun:1.4.5-slim`, arm64, `@napi-rs/canvas` 1.2.1, the font pack registered), in three setups: no
other font, `fonts-noto-cjk`, and `fonts-noto-cjk` with `fonts-dejavu-core`.

| Noto Serif's place, after a missing font | Chinese is serif | Latin letters unchanged |
|---|---|---|
| Last, after `sans-serif` or a pack font | yes, both Noto setups | yes, all setups |
| Before `sans-serif` or a pack font | yes, both Noto setups | no in both Noto setups |

- The generic `sans-serif` was not Noto Sans CJK in either Noto setup.
- `English 12 ✓ ① ■ → ★` and curly quotes, in Calibri and in a missing font, had the same picture and width under every
  language, in all setups.
- The canvas's `inherit` follows `LC_ALL`, then `LANG`. It ignored `LC_CTYPE` and `FC_LANG`.
