# @officeview/stream-server (demo)

The WS-only stream server of the server-streaming design
(`docs/superpowers/specs/2026-11-07-server-streaming-design.md`).
Private workspace (`private: true`): it is not published to npm and is not part
of the `officeview` package. It imports the library's TypeScript sources
directly and never React. It is a reference implementation: a deployment
supplies its own `authorize` and `resolveDocument` hooks (see below). The
browser side is `<OfficeFile data={{ kind: 'stream', url, token }}>`; see "The
browser side" at the end of this file and the main README's "Server streaming".

```bash
bun run stream:demo                 # --demo, serves ./corpus, ephemeral key
# ws://localhost:8787/stream?doc=pypptx-test.pptx            protected (final-raster)
# ws://localhost:8787/stream?doc=pypptx-test.pptx&relaxed=1  audited commands session (--demo only)
# ...&copy=1                                                 text copy uncapped (--demo only; runtime checks of the controller's text/cells)
bun run test:server                 # bun test (napi preload via bunfig)
```

Outside `--demo` the server refuses to start without `OV_STREAM_KEY` (32 bytes,
base64) or `OV_STREAM_KEYRING`, and an allowed origin (`--origin` /
`OV_STREAM_ORIGINS`). Setting both key variables is an error.

**Key rotation.** `OV_STREAM_KEYRING=<path>` names a JSON file
`{"current": 2, "keys": {"1": "<base64 32 B>", "2": "<base64 32 B>"}}`
(generations are integers 1..255). New sessions are issued under `current`;
each audit row records its `keyGeneration`. To rotate: add a new generation,
switch `current` to it, and keep every older generation until the audit rows
issued under it have expired, so leaked captures from that era stay traceable.
`OV_STREAM_KEY` alone is a keyring with generation 1.

**Audit store.** `OV_AUDIT_DB=<path>` (required outside `--demo`; `--demo`
keeps an in-memory store) names a SQLite file (`bun:sqlite`, WAL,
`synchronous=FULL`, created mode 0600; keep it on local disk and back it up
with its `-wal`/`-shm` files). It holds the write-once audit rows, one
delivery record per `(sid, unit, scale)` served to a forensic session (status
`l1` or `unmarked` with its reason, plus the SHA-256 of the canonical PNG the
mark was applied to), the per-generation token counters, and the trace tool's
detection log. Ordering: a session's row is durable before its manifest is
sent, and a delivery record before its frames; a failed write refuses (HELLO
closes 4009 `policy-refused`; a unit is refused `policy-refused`), never sends
unrecorded. Rows and their deliveries are deleted after 90 days (at startup
and hourly); token counters are never reset.

- **One endpoint.** `GET /stream` WebSocket upgrade from an allowlisted
  `Origin`; every other HTTP request is 404. There is no file route.
- **Your hooks.** `authorize(req)` decides the viewer and per-session policy;
  `resolveDocument(req, decision)` returns the bytes. `src/demo-hooks.ts` is
  the demo pair (bare file names inside one directory).
- **Protected by default.** Hidden content is removed before parsing
  (`src/policy.ts`, fail-closed); units ship as metadata-free PNGs with the
  visible mark composited. Each raster unit also carries the session's own
  invisible Layer-1 pixel mark (`l1-bch512x40@1`; `src/mark/`), added per
  session after the shared cache. The audit row records the token, salt and
  keyed message issued at HELLO, and separately the layers actually delivered
  (`forensicLayers`, counts of marked/unmarked raster units); `untraceable` is
  derived from what was delivered, never from issuance alone. Command units (`projection: 'relaxed'`) carry
  no forensic mark yet (`forensic-commands-unmarked` notice); `forensicMark:
  false` sends `forensic-off`. Audit rows are kept in the audit store above.
- **Fonts.** `fontpack/` (20 OFL faces, `pack.json` pins their hashes);
  Calibri/Cambria/Arial/Helvetica/Times New Roman/Courier New are painted
  with their metric-compatible pack faces. Verify: `bun scripts/stream-s1/fontpack-lock.ts`.
  The pack has no Chinese, Japanese or Korean glyphs: see the next section.

## Connecting your sign-in and documents

The server has two hooks: `authorize(req)` decides who may view and under which policy, and
`resolveDocument(req, decision)` returns the file. There are three ways to supply them. Set one; setting both
`OV_AUTH_URL` and `OV_HOOKS`, or either with `--demo`, stops the server at start.

| Way | Setting | Suits |
|---|---|---|
| HTTP callback | `OV_AUTH_URL`, `OV_AUTH_SECRET`, `OV_DOC_HOSTS` | Running the server as it ships, with the logic in your own app |
| Mounted module | `OV_HOOKS=/absolute/path/hooks.ts` | Logic beside the server, in a file that exports `authorize` and `resolveDocument` |
| Directory | none (`--doc-dir`) | The demo, and trials: every viewer is `demo`, files come from one folder by name |

**HTTP callback.** At each open and each resume the server sends:

```
POST <OV_AUTH_URL>
authorization: Bearer <OV_AUTH_SECRET>
content-type: application/json

{ "v": 1, "token": "<the viewer's token>", "ip": "203.0.113.9", "origin": "https://app.example",
  "url": "https://stream.example/stream?doc=42", "resume": { "sid": "…", "verified": true } }
```

`token` is the `token` the viewer was given (`<OfficeFile data={{ kind: 'stream', url, token }}>`), and is left out
when there is none. `url` is the stream URL the viewer opened, as the server received it (so `http` or `https`
where the viewer wrote `ws` or `wss`); your own query parameters arrive in it. `resume` is present only when a
dropped connection comes back: the viewer sends its token again, so answer as you would at an open, for the same
viewer (another `viewerId` refuses the resume). A session belongs to the address it was opened with: a resume from
any other path or query is refused before you are asked, so the services you answer for one document never reach
another. Answer `200` with:

```json
{
  "viewerId": "alice@example.com",
  "role": "audience",
  "policy": { "copy": { "maxParagraphs": 20 }, "print": false },
  "document": { "url": "https://files.example.com/contracts/42.docx", "headers": { "Authorization": "Bearer …" }, "name": "42.docx" }
}
```

- Every field is optional except `document` at an open. `policy` takes the fields of `AuthDecision.policy`
  (`src/hooks.ts`), described in the sections below; left out, the protected defaults apply. A policy field of
  the wrong type (`"print": "false"`), or one that is not a policy field, refuses the session: a typing mistake
  never opens a session with more than you meant. On a resume `document` is ignored.
- Leave `document.name` out and the viewer is shown "document". No name is made from the URL, whose path may
  hold a download credential.
- `resume.verified` is `true` when the server has checked the viewer's proof against the live session. When it is
  `false` the proof was not the live session token, `token` holds that unverified proof in place of the viewer's
  token, and the resume is refused unless you answer `"resumeGranted": true`. Answer that only for a proof your
  own app issued and has just checked; a viewer token that merely looks valid is not one.
- Answer `401`, `403` or `404` to refuse the viewer.
- The document is fetched with `GET` from `document.url`, with `document.headers` (at most 16) and never with the
  callback secret. Where it is fetched from must be listed in `OV_DOC_HOSTS` (comma-separated, for example
  `https://files.example.com,minio.storage.svc:9000`). An entry is an origin (`https://files.example.com`: that
  scheme only, the way to insist on TLS), a host and port (`minio.storage.svc:9000`: either scheme), or a bare
  host (its default port under either scheme). Storage headers sent over plain `http` can be read on the way, so
  list an `https://` origin for anything outside the cluster.
- The fetch stops when the viewer's connection closes, so an abandoned open does not keep downloading.
- **Everything fails closed.** Any other status, a redirect, an answer that is not this shape or is over 64 KiB, a
  callback that takes more than 5 seconds, a document host that is not listed, a document fetch that is not `200`
  or takes more than 30 seconds, and a file over `OV_DOC_MAX_MB` each refuse the session (`auth-failed`).
  `OV_DOC_MAX_MB` is 128 by default and at most an eighth of `OV_DOCUMENT_CACHE_MB`, because an open document is
  charged eight times its file size; a larger value stops the server at start. One line is logged, without the token, the secret or the document URL.
- `OV_AUTH_SECRET` is at least 16 printable ASCII characters, with no spaces or line breaks (watch for the
  trailing newline of a secret file). `OV_AUTH_URL` or `OV_HOOKS` set but empty stops the server at start: it
  never falls back to the directory hooks. `OV_AUTH_URL` may be `http://` for a service inside the same
  cluster; use `https://` anywhere else.

**Mounted module.**

```ts
// /etc/officeview/hooks.ts
export const authorize = async (req) => (await myLookup(req.token)) ? { viewerId: '…', policy: {} } : null
export const resolveDocument = async (req, decision) => ({ bytes: await myStore(req.url), name: 'a.docx' })
```

The two functions have the types `Authorize` and `ResolveDocument` of `src/hooks.ts`. Returning `null` from either
refuses the viewer. A file that cannot be loaded, or that lacks either export, stops the server at start.

## Behind a proxy

With a gateway or load balancer in front, every reader reaches the server from the proxy's address. The audit row
would record that address for everyone, and the connection limit per address would count all readers together. Set
`OV_TRUSTED_PROXIES` to the proxies' addresses or ranges (comma-separated, IPv4 or IPv6, for example
`10.0.0.0/8,fd00::/8`). `X-Forwarded-For` is then believed when the connection comes from one of them, and is read
from the right: the first entry that is not itself a trusted proxy is the reader. A connection from anywhere else,
a missing header or a malformed one keeps the socket's address, so a reader cannot choose what is recorded. Unset,
the header is never read.

## Limits

Each is a whole number. Unset keeps the default; a value out of range stops the server at start.

| Setting | Default | Range | What it limits |
|---|---|---|---|
| `OV_WORKERS` | half the cores, at most 8 | 1 to 64 | Render workers |
| `OV_MAX_SOCKETS` | 256 | 1 to 65535 | Open sockets; the next one is answered `503` |
| `OV_RENDER_CACHE_MB` | 512 | 16 to 1048576 | Rendered pages and tiles kept for reuse |
| `OV_DOCUMENT_CACHE_MB` | 1024 | 16 to 1048576 | Open documents, each charged eight times its file size; one that cannot fit is refused |

## Health, metrics and shutdown

`OV_METRICS_PORT=<port>` opens a second listener for the platform that runs the server. Keep it off the internet:
the public port still answers only `/stream`. Unset, nothing listens.

| Route | Answer |
|---|---|
| `GET /healthz` | `200` while the process answers |
| `GET /readyz` | `200` when a new session can be served. `503` with the reason otherwise: `draining`, `no-render-worker` (none has finished loading, which is also the answer for the first moments after start), or `audit-store-not-writable` (a trial write, rolled back, failed) |
| `GET /metrics` | Prometheus text |

Metrics, all prefixed `officeview_`: `sockets`, `sessions`, `documents`, `render_cache_entries`,
`render_cache_bytes`, `workers`, `render_jobs_running`, `render_jobs_queued`, `render_reserved_bytes` and `draining`
(gauges); `sessions_opened_total`, `worker_recycles_total`, `worker_retirements_total`, `closes_total{reason}` and
`upgrades_refused_total{status}` (counters); and `build_info{version}`. `sessions` is the one to scale on. No metric
carries a document name, a viewer or an address.

**Shutdown.** On `SIGTERM` (or `SIGINT`):

1. `/readyz` answers `503 draining`, and every new socket is answered `503`.
2. Open sessions go on being served for `OV_DRAIN_SECONDS` (0 to 3600, default 30). If they all end sooner, so does
   the wait.
3. Each socket still open is closed with code `1012` (service restart). These sessions are not kept for a resume.
4. The workers, the audit store and the media files are closed, and the process exits `0`.

A second signal exits at once. Give the platform a termination grace longer than the drain window plus the time
your workers need to close; on Kubernetes, `terminationGracePeriodSeconds` of the window plus 30 is a fair start.

**Which build served a page.** Each audit row records `server: { version, image? }`: the server's version, and the
value of `OV_IMAGE` when it is set (the image reference or digest, at most 200 characters). The trace tool renders
the page again, so it must run from the build that served it.

**What the reader sees.** A viewer whose session is closed with `1012`, or whose resume the server refuses
because it no longer holds the session (a server that stopped without a drain), or who cannot reach the server
to resume at all, opens a new session from the same `url` and `token` by itself: it waits half a second, and tries again after 2 and 5 seconds if the new
server is not up yet. A paged document keeps its place and returns to its opening zoom, a sheet comes back at its start, and
`onStreamNotice` reports `reopened`. It does this
once: a new session that ends the same way within a minute stays ended, with the usual message. The viewer's
`token` must therefore still be valid for a second open; a single-use token ends the view as before.

## Logs

`OV_LOG_FORMAT=json` writes one JSON object per line for a log collector:

```
{"ts":"2027-01-02T10:00:00.000Z","level":"info","component":"stream","msg":"SIGTERM: draining","signal":"SIGTERM"}
```

`ts`, `level` (`info`, `warn`, `error`), `component` and `msg` are always present; an event may add fields of its
own. The default, `text`, is the same line for a person: `[stream] SIGTERM: draining signal=SIGTERM`. In both,
information goes to stdout and warnings and errors to stderr, and no line carries a token, a secret or a document
URL. A line is always one line: text replaces control characters with a space and quotes a field value that has
a space, a quote or an `=`; JSON escapes them. With `OV_LOG_FORMAT=json`, a server that fails to start says so in
one JSON line (`"msg":"failed to start"`) and exits with status 1. Sessions themselves are recorded in the audit store, not in the log.

## Chinese, Japanese and Korean text

Install Noto CJK where the server runs. On Debian or Ubuntu:

```bash
apt-get install -y fonts-noto-cjk
```

Without it these characters are drawn as empty boxes, unless the host has
another font with them. The image grows by about 115 MB.

- **Style.** Text in a font the server knows as a serif one (SimSun, MS Mincho,
  PMingLiU, Batang and similar, by English or native name) is drawn in Noto
  Serif CJK, and in a sans one in Noto Sans CJK. The named font itself is used
  if the host has it. Latin letters do not change. The list is in
  `src/cjk-fonts.ts`.
- **Regional shapes.** The same character can look different in China, Taiwan,
  Hong Kong, Japan and Korea. The first of these that names a region decides:
  1. in PowerPoint, the language of the text run, when it is one of these;
  2. the font named for the text;
  3. the file's default Asian font (Word styles or theme, Excel's first font);
  4. the server's language: `LC_ALL`, or else `LANG`;
  5. the file's language settings.
- **`LANG` is part of the layout fingerprint.** Set it to the language of most
  of your readers, for example `LANG=ja_JP.UTF-8`, and keep it: after a change
  `trace` renders older marked pages differently. `en_US.UTF-8` and `C` count
  as the same.
  Installing or removing Noto also changes how such pages render, and the
  fingerprint does not show it.
- **Relaxed sessions** get such pages as images, because the font pack that the
  browser draws with has no glyphs for them. On a server that lacks some of them
  too (Chinese, Japanese kana and Korean are checked separately), text in a
  font of the pack, such as Calibri, is still sent, and the browser
  draws it with the reader's own fonts; text in a named Asian font is an image
  either way. A viewer's mark does not decide: on a page sent as drawing
  commands, the browser draws Asian characters in it with the reader's own fonts.
- **Limits.** Word's language per run is not read, so Japanese text set in
  Calibri in a file with no Asian default follows `LANG`. Many
  ordinary Office files name no Asian font at all; they follow `LANG` too, or
  the file's language settings if `LANG` is not Asian.
  Speaker notes are plain text in one font, drawn in the language that most of
  their Asian text is marked with, or else as `LANG` says. A run in another
  language, such as Serbian, keeps its own letter forms, except where one piece
  of it also holds Asian characters. Kaiti and similar brush styles are drawn as
  serif.

Tests: `test/cjk-*.test.ts`. The one with real glyphs, `cjk-glyphs.test.ts`,
runs only with `OV_CJK_REQUIRED=1` (CI job `server-cjk`). Results:
`docs/validation/server-cjk-fonts.md`.

## Forensic mark (Stage 2a)

The render cache holds one canonical PNG per unit; a forensic-on session's
raster units then go through a per-session pool `encode` job (decode → embed
the session's 512-sign code over the page-keyed basis → lossless re-encode),
at most 2 in flight per session. Units too small to carry 512 cells ship with
the visible mark only and a `diag forensic-unmarked`. Integration proof on
served bytes (ΔE00, §13.5 survival at the Stage-0 τ, unmarked captures never
attributing): `docs/validation/streaming-s2.md`. Detection tooling, τ
recalibration and audit persistence are Stage 2b; the τ table the trace tool
ships (`server/src/detect/tau.ts`) and the Stage-2 gate (survival, null false
attribution, collusion and capture-geometry batteries through `trace()` on
served bytes) are in `docs/validation/streaming-s2b.md`.

## Investigator tool: `detect` (Stage 2b)

An authorized investigator gives the tool a leaked screenshot (PNG or JPEG),
the document and the page, and gets one plain line per image. Run it from the
repo root with the napi preload (the same backend the server uses):

```bash
OV_STREAM_KEY=<base64 master> bun --preload ./scripts/stream-s0/napi-preload.ts server/scripts/detect.ts \
  --image leak1.png [--image leak2.jpg …] --doc deck.pptx --page 3 \
  --audit-db /var/lib/officeview/audit.db [--keyring keyring.json] [--investigator "J. Doe"] [--json]
```

`--page` is 1-based. Keys come from `--keyring <file>` (same JSON as
`OV_STREAM_KEYRING`), else `OV_STREAM_KEYRING` / `OV_STREAM_KEY`; every
generation in the ring is tried. The audit store is opened in trace mode: rows
and deliveries are never modified, and the store must already exist.

One line per image, one of:

```
<image>: TRACED — session <sid>, viewer <id|unknown>, ip <ip>, started <UTC>, key generation <g>, page <N> (z 22.52, margin 21.49)
<image>: POSSIBLE COLLUSION — candidates <sid> (z …), …; no single viewer named
<image>: NO MATCH — mark below threshold (best z 5.68); nothing attributed
<image>: NO USABLE SIGNAL — <reason>
<image>: REFUSED — <count> candidates exceed the detector limit (4194303)
```

Reasons: no mark signal; geometry not supported (rotated, skewed,
photographed); page never delivered marked; no audit record of the page being
viewed; re-rendered page differs from what was served (renderer or font
drift); served by another version of the server, which drew it differently
(each delivery row records the renderer version of the build that wrote it,
and a row that differs from the re-render under another version, or under
none, is reported this way: trace it with that version). A margin that cannot be computed (a single scored candidate) prints as
`n/a`. `--json` prints `{ "image", "answer" }` per line, where `answer` is the
tool's structured answer.

Every image appends a detection log row (time, OS user, `--investigator`,
image SHA-256, the document's per-generation refs, page, answer text, session)
before its answer is shown. Key material is never printed or logged. Exit
codes: 0 every image answered; 2 usage or configuration error; 1 internal
error. The decision thresholds are the Stage-0 provisional values until the
Stage-2b calibration.

## Text services: search, copy, screen-reader text (Stage 3a)

Spec: `docs/superpowers/specs/2026-11-11-streaming-s3-design.md` §4.1;
measurements and test map: `docs/validation/streaming-s3a.md`.

**Only text the page shows is answered.** Each unit's text is recorded with
the visible mark muted. It is then joined against the occlusion evidence of
a paint pass (`server/src/text/join.ts`), and every span the join cannot
prove visible is withheld, never approximated. The served index holds only
the characters that passed. A copy can therefore contain an extra line break
where something in the paragraph was withheld, or at a page break. In a
`visible-only` session hidden content is never answered. In an audited
`contentPolicy: 'full'` session it is on the page and is answered like
other text. Speaker notes are never indexed. XLSX answers the painted
display text, never values or formulas. Text drawn as glyph outlines (warped
WordArt) is withheld.

**Turning services on** — in your `authorize` hook:

```ts
authorize: async (req) => ({
  viewerId: 'alice@example.com',
  policy: {
    copy: { maxParagraphs: 20, maxSessionParagraphs: 200 },  // or 'full', or false (default)
    textA11y: true,                                            // optional, see below
  },
})
```

- `copy`: `false` (default) is off. `'full'` is uncapped. `{ maxParagraphs,
  maxSessionParagraphs? }` caps each copy and, optionally, the session's
  total. A cap that is not a positive safe integer turns copy **off** (fail
  closed).
- `textA11y` (screen-reader text) resolves to one mode:
  - left out: follows `copy` — `'full'` ⇒ `unit`, capped ⇒ `focused`,
    off ⇒ `off`;
  - `true`: `unit` when copy is off or `'full'`, `focused` when copy is
    capped;
  - `false`: always `off`.
  `textA11y: true` with copy off puts the page text in the DOM for
  assistive technology, where any script on the page can read it. That is
  your choice to make.
- **Search is always on** (`can.search: true`). There is no switch. It is
  limited by rate only. Answers are highlight boxes, never text, and are not
  counted or audited per query. Repeated probing can still reconstruct text
  with copy off (parent spec §19).
- Turning copy or a11y on does not mark the session `relaxed`. The audit row
  records the resolved services instead.
- The manifest carries `can.copy`, `can.textA11y` and
  `caps: { copy: null | { maxParagraphs, maxSessionParagraphs }, a11y: 'off' | 'unit' | 'focused' }`
  ('full' ⇒ both caps `null`), so the viewer can explain a refusal.

**What counts as a paragraph.** One Word paragraph is 1, whether in the
body, a table cell, a header or footer, or a footnote. One spreadsheet cell
is 1, wrapped or merged. One paragraph of a text box or shape is 1. A
paragraph that crosses a page break counts once on each page. Empty
paragraphs count 0. Painters announce paragraphs through an optional
recording hook (`RECORD_GROUP`, `src/core/text-recording.ts`) that local
viewing does not define.

**Caps.** A copy over `maxParagraphs`, or one that would take the session
past `maxSessionParagraphs`, is **refused with the cap stated** and copies
nothing. A copy is never truncated. One copy is also at most 4 MiB of UTF-8,
even under `'full'`. Session totals:
- they are held per stream session (sid) in server memory, and they are a
  running total: copying the same paragraph twice counts twice;
- they survive a resume of the same session. If `authorize` returns
  different `copy`/`textA11y` on resume, the new values apply, the amount
  already used is kept and measured against the new caps, and the viewer
  follows the change (its screen-reader layer is removed and its selection
  cleared when the service turns off);
- they **reset when the viewer opens the document again** (a new session).
  A quota per viewer across opens would need your own storage; Stage 3
  has none;
- a copy whose answer is lost to a dropped connection still counts. It is
  never re-issued.

**Screen-reader modes.**
- `unit`: the text of each page, one paragraph per element, fetched when the
  page first comes into view. Audited per request; not counted against the
  caps.
- `focused`: one button per paragraph, "Paragraph k of n. Press Enter to
  read.". Enter fetches that one paragraph. Each paragraph read counts 1
  against `maxSessionParagraphs` (shared with copy) and is audited.
- `off`: no text layer.

When both copy and a11y are off, the view says "text unavailable in this
viewing mode" once.

**Wire** (client → server, each with `reqId` and `token`; server → client
answers are JSON text messages of ≤ 48 KiB of UTF-8 each, chunked):

| request | answer |
|---|---|
| `{ type: 'search', query, caseSensitive? }` | `search-result { matches: [{ unit, rects }] }` …, then `search-done { total, truncated }` |
| `{ type: 'select', range }` | `select-result { units: [{ unit, rects }], paragraphs }` …, `last: true` on the final one |
| `{ type: 'copy', range }` | `copy-result { seq, text, last }` … (concatenate in `seq` order) |
| `{ type: 'a11y', unit, paragraph? }` | `a11y-result { seq, paragraphs: [{ rect, text? }], last }` … |

`range` is `{ all: true }` or `{ anchor: { unit, x, y }, focus: { unit, x, y } }`,
in page px at scale 1. With `words: true` beside the two points the selection
grows to whole words at both ends, and one point (anchor = focus) is the word
under it, or nothing when no text is within a line's height of it (a hold by
touch). `rects` are flat `[x, y, w, h, …]` per unit.

**Refusals** (`{ reqId, type: 'refused', code, limit?, requested? }`; the
session stays open):

| code | when |
|---|---|
| `text-unavailable` | select or copy with copy off; a11y with a11y off |
| `copy-too-large` | over `maxParagraphs` (`limit` = the cap, `requested` = the paragraphs selected); over 4 MiB (`limit` = 4194304, `requested` = bytes when known); an a11y answer over 4 MiB of text (`limit` = 4194304, `requested` = bytes), over 20,000 paragraphs (`limit` = 20000, `requested` = the paragraph count), or with one paragraph over 48 KiB (`limit` = 49152) |
| `copy-quota-exhausted` | the session total would pass `maxSessionParagraphs` (`limit` = the cap, `requested` = this copy's paragraphs; 1 for a focused read) |
| `rate-limited` | over the `'text'` rate, or the pool is saturated |
| `copy-timeout` | a copy passed the server's render deadline. Nothing is copied, counted or audited. The viewer says "This selection took too long to copy. Try a smaller selection." A viewer older than this code reads it as `policy-refused`. |
| `policy-refused` | malformed arguments, or an internal failure |
| `session-rotated` | a request under a superseded token. The client re-issues a unit request, a search or a select once under the new token. A copy or an a11y read rejects and is not replayed (it may already have counted). |

**Rates and limits.**
- Rate class `'text'`: 60 requests per minute per session, covering search,
  copy and a11y (refused off-mode a11y requests included). An overflow is
  refused `rate-limited` and does not count toward the breach window that
  closes the socket (4008). Select uses only the general message budget
  (120 per 10 s), and the viewer sends at most one select every 200 ms.
- A query is at most 256 UTF-16 units. A search answers at most 5,000
  matches (`truncated: true` beyond). A single match too large for one
  message is left out and also marks the answer truncated. One search runs
  per session; a new one supersedes it. The worker stops matching once it
  has the matches still wanted (in unit, line, position order) and stops
  building highlight rects once 100,000 are reached in a job of 8 units
  (it may overshoot by the rects of the one match that passes the bound,
  which is dropped); such a job ends the search with what it has,
  `truncated: true`.
- The viewer rejects any answer of more than 4,096 messages, a select of more
  than 20,000 rects, and an a11y answer over 4 MiB of text or 20,000
  paragraphs. A single a11y paragraph over 48 KiB refuses the request.
- A page that records more than 3 MiB of text pieces (about 12,000) is
  refused for text services. The served index is cached up to 32 MiB per
  document per render worker.

**Audit.** The audit store gains two tables. Neither holds any text.
- `copies (sid, kind, paragraphs, from_unit, to_unit, at)`: one row per
  answered copy (`kind 'copy'`) and one per a11y request that returned text
  (`kind 'a11y'`: a `unit` page, or a `focused` paragraph). Refused requests,
  empty selections and rects-only a11y answers write none.
- `services (sid, copy, text_a11y, at)`: one row per resume that changed the
  resolved services. The open row is write-once and keeps the value at open.

`AuditTable.get(sid)` returns `services` (at open), `servicesChanged`, and
`copied: { events, paragraphs }` (copies only, not a11y). A copy's record is
durable before its text is sent; a failed write refuses it.

**Viewer messages** (exact): 'Selection too large to copy (limit: N
paragraphs).', 'Copy limit for this session reached (N paragraphs).',
'Selection too large to copy.' (the byte cap), 'Too many requests. Try again
shortly.', 'Copy failed.', and 'Text unavailable.' (a11y). The search bar
shows 'too many requests', 'search unavailable', 'search failed' or 'query
too long'.

**Yield.** `bun --preload ./scripts/stream-s0/napi-preload.ts server/scripts/text-yield.ts`
prepares every corpus unit and prints, per format, the spans served and the
withheld spans by cause (`docs/validation/streaming-s3a.md`).

## Printing (Stage 3b)

Spec: `docs/superpowers/specs/2026-11-11-streaming-s3-design.md` §4.2 and
its 2026-11-13 amendment; measurements and test map:
`docs/validation/streaming-s3b.md`.

**What prints.** The server obtains a print-resolution raster for each page
(scale 2, or scale 1 when a page or the whole job is too large at 2). It may
come from the shared canonical render cache, the same deterministic bytes a
screen render at that scale would have. The visible mark is part of that
raster, and the session's forensic mark is applied per page and per request,
exactly as on screen; a page too small to carry the forensic mark
(`capacity` / `all-masked`) prints with the visible mark only and is audited
as an `unmarked` delivery. The viewer writes those print
rasters into one PDF, a page per unit at the unit's size, and prints it from a
hidden iframe (a browser that cannot print a PDF from a frame prints the
rasters as images from that iframe instead). It never prints the canvases it shows: the
remote view is hidden in print media, so the browser's own Print menu
prints a blank page. A page is one streamed unit: a DOCX page, a PPTX slide
(no notes pages or handouts), an XLSX sheet unit as it streams. In a
`visible-only` session hidden slides are not units and never print; in an
audited `contentPolicy: 'full'` session they print as they show.

**Turning it on or capping it** — in your `authorize` hook:

```ts
authorize: async (req) => ({
  viewerId: 'alice@example.com',
  policy: {
    print: { maxPages: 20, maxSessionPages: 100 },  // or true (default, uncapped), or false
  },
})
```

- `print`: `true` (the default) prints the whole document with no dialog.
  `false` turns print off: no Print button, and Ctrl/Cmd+P inside the view
  does nothing.
  `{ maxPages, maxSessionPages? }` caps each job and, optionally, the
  session's total. A cap that is not a positive safe integer, or any other
  value, turns print **off** (fail closed).
- The manifest carries `can.print` and
  `caps.print: null | { maxPages, maxSessionPages }` (uncapped ⇒ both
  `null`; print off ⇒ `null`).
- With a cap, Print opens a "Print pages" dialog with From and To page
  numbers (defaults 1 and the smaller of the page count and `maxPages`) and
  the lines "Up to N pages per print." / "Up to N pages in this session.".

**Caps.** A job over `maxPages`, or one that would take the session past
`maxSessionPages`, is **refused with the cap stated** and prints nothing. A
job is never truncated. Session totals:
- are held per stream session (sid) in server memory, as a running total:
  printing a page twice counts twice;
- survive a resume. If `authorize` returns different print caps on resume,
  the new caps apply and the pages already printed are kept and measured
  against them;
- **reset when the viewer opens the document again** (a new session);
- are charged when the job is accepted, before its first page. A job that
  is cancelled or fails part-way (render error, lost connection) stays
  charged, and nothing prints on the viewer.

**Wire** (client → server, with `reqId` and `token`):

| message | meaning |
|---|---|
| `{ type: 'print', from, to }` | print units `from..to` (0-based, inclusive) |
| `{ type: 'print-cancel' }` | stop the job with this `reqId`, running or still being validated (a job cancelled before `print-start` sends nothing and is not rated, audited or charged); anything else is ignored, never answered |

Server → client on the job's `reqId`: `print-start { pages, scale }`, then
exactly `pages` PRINT_RASTER (kind 8) messages in ascending unit order (body
`u32 LE unitIndex` + the UNIT_RASTER body: `u32 w, u32 h, u32 pngLen, PNG`),
then `print-done { pages }`. A page's raster size `w` satisfies
`(unit.w − 1) × scale < w ≤ unit.w × scale` (the same for `h`), where `unit`
is the manifest size: the renderer rounds after scaling and the manifest
before. A failure at any point is one `refused` and nothing more.

**Refusals** (`{ reqId, type: 'refused', code, limit?, requested? }`; the
session stays open):

| code | when |
|---|---|
| `print-too-large` | over `maxPages` (`limit` = the cap, `requested` = the job's pages); or the pages fit neither scale 2 nor 1 (each page ≤ 8192 px per axis and ≤ 64 MiB of RGBA, the job ≤ 1 GiB of RGBA in all): no `limit` |
| `print-quota-exhausted` | the session total would pass `maxSessionPages` (`limit` = the cap, `requested` = the job's pages) |
| `rate-limited` | over the `'print'` rate, a job already running or being validated on the session when the request arrived (or a cancelled job's last pages still settling), or the render pool is saturated |
| `policy-refused` | print off, a malformed range or token, a page outside the size contract, a dropped send, or an internal failure |
| `session-rotated` | a `print` under a superseded token: the viewer re-issues it once under the new token (nothing was charged). A job whose connection drops mid-way is not re-issued (it stays charged). |

**Rates and limits.**
- Rate class `'print'`: 10 jobs per minute per session, counting every
  `print` request that reaches the rate check (jobs then refused by a cap
  included). An overflow is refused `rate-limited` and never counts toward
  the breach window that closes the socket (4008).
- One job at a time per session; at most 2 pages rendering or waiting to be
  sent. A page is not rendered or sent while the socket holds more than
  4 MiB unsent (`PRINT_SEND_HIGH_WATER`); sockets keep Bun's default 16 MiB
  `backpressureLimit`.
- PRINT_RASTER: 8 MiB encoded, 64 MiB decoded. The viewer reserves
  `8 MiB + 2 × pageCap` from its 96 MiB per-session admission for a job,
  with `pageCap` at most 44 MiB, so **a page whose PNG is over about
  44 MiB cannot print** from a stream (the job fails). It holds at most
  192 MiB of PNG per job, and a job whose images would decode to more than
  1 GiB of RGBA at the announced scale (Σ `w × h × 4`, the server
  planner's own budget, checked at `print-start` from the manifest sizes
  and again per page) is failed before any page is kept (either way:
  "This document is too large to print from the viewer.").
- The viewer checks every page against the job (index, order, count, scale,
  size) and prints nothing when anything does not match.

**Audit.**
- `prints (sid, pages, from_unit, to_unit, scale, at)`: one row per
  accepted job, durable before `print-start` (a failed write refuses the
  job). Refused jobs write none.
- With the forensic mark on, each page also gets a `deliveries` row like a
  screen unit (the same unit and scale already delivered on screen is not
  repeated).
- The open row's services (`AuditRow.services`) include the resolved
  `print`, and `services` (one row per resume that changes the services)
  gains a `print` column. A store created before Stage 3b is migrated
  in place (`ALTER TABLE`). Its older rows have no print value and read
  `print: false`, which means "not recorded", not "print was off".
- `AuditTable.get(sid).printed` is `{ jobs, pages }`.

**Viewer messages** (exact): 'Preparing pages D of T…' (with Cancel), 'Too
many pages to print at once (limit: N pages).', 'This document is too large
to print from the viewer.', 'Print limit for this session reached (N
pages).', 'Too many requests. Try again shortly.', and 'The document could
not be printed. Please try again.'. A cancel shows nothing. When the
session ends, an unfinished print stops silently (including one whose
pages have arrived but whose print frame is still loading them; it never
opens the print dialog) and Print is hidden; the viewer's "Viewing session
ended" line is the only message.

**Honest limits.** The `unit` op still serves screen rasters, so print caps
limit printing, not capture: what the viewer sees can be screenshotted, and
the marks trace it. See parent spec §19 item 11.

## Presenting (Stage 3c)

Spec: `docs/superpowers/specs/2026-11-11-streaming-s3-design.md` §4.3 and
its 2026-11-14 amendment; test map and measurements:
`docs/validation/streaming-s3c.md`.

**What it does.** `present()` on a streamed PPTX, or the view's Present
button and F5, runs a full-screen show from the server's marked slide
bitmaps:

- forward, back, `goTo()`, black and white screens, and Esc;
- single-screen Presenter View (Alt+F5) or a presenter window.

Hidden slides never appear and are not counted: `slideIndex`, `goTo()` and
the counter count shown slides only. Builds, transitions and Morph play on
animated slides (piece 4, next section); there is no media yet, and an
unanimated slide shows its final image. A slide that fails to
stream shows "Slide n could not be shown (code)" and the show stays
navigable. Revocation or expiry ends the show (`ended` resolves). The show
never renders the file locally.

**Speaker notes** — only for a presenter, in your `authorize` hook:

```ts
authorize: async (req) => ({
  viewerId: 'alice@example.com',
  role: 'presenter',          // the default is 'audience': no notes, ever
  policy: { notes: true },    // the default; false (or any value but true/undefined) turns notes off
})
```

- The manifest carries `can.present` (true for every PPTX session) and
  `can.notes` (`role === 'presenter'` and notes on).
- A resume may change `notes`, recorded in `services.notes`, but not
  `role`, which closes `auth-failed`.
- `present({ presenterView: true })` without `can.notes` is refused
  `not-presentable` before anything opens, and `'auto'` then opens no
  presenter window.
- Under audited `contentPolicy: 'full'`, hidden slides are units flagged
  `hidden: true` in the manifest, and the show skips them. Under
  `visible-only` they are not units.

**What notes look like.** The notes are an image drawn by the server: the
notes body text (what local Presenter View shows) as plain text on white.

- Width: 720 CSS px × scale (1 or 2, by the viewer's DPR).
- Height: up to 8,192 device px. Longer notes end with the drawn line
  "Notes continue — too long to show in full.".
- A slide with no notes gets a white image.
- Every image carries both marks; one that cannot carry the forensic mark
  is refused.
- Notes show only in Presenter View's notes pane, never on the audience
  surface.
- They are asked for once a slide has been current for 300 ms.
- They are never cached on the server: each request is drawn and audited
  again.
- No notes text, PPTX bytes or media bytes go over the wire.

**Wire** (client → server, with `reqId` and `token`):

| message | meaning |
|---|---|
| `{ type: 'notes', unit, scale }` | the notes image of `unit` at `scale` (a server scale bucket) |

Server → client on the `reqId`: `notes-start { w, h, scale }`, then one
NOTES_RASTER (kind 7) message (`u32 LE unitIndex` + the UNIT_RASTER body);
or one `{ reqId, type: 'error', code }` and nothing more:

| code | when |
|---|---|
| `policy-refused` | no `can.notes` (an audience viewer, `notes` off, a resume that turned it off), not a deck, a bad scale or token, an image that cannot carry the forensic mark or is over the cap, an audit write failure |
| `invalid-unit` | a unit out of range, not an integer, or a hidden slide |
| `rate-limited` | over the `'notes'` rate, or the render pool is full |
| `session-rotated` | a superseded token: the viewer re-issues once |

**Rates and limits.**
- **Notes rate.** Rate class `'notes'`: 30 requests per minute per session.
  An overflow is refused `rate-limited` and never counts toward the 4008
  breach window.
- **Slide rate.** Slides ride the `'unit'` rate (60 per minute; a third
  breach inside 60 s closes 4008). The show holds itself to 48 unit
  requests in any 60 s and prefetches 2 next + 1 previous. A held arrow key
  slows its fetching ("Loading slide n") instead of tripping 4008.
- **NOTES_RASTER caps.** 8 MiB encoded and 64 MiB decoded. Per request,
  the viewer admits exactly the declared image (`notes-start`'s `w × h`),
  and a frame of any other size is rejected.
- **Tallest images.** The tallest scale-2 notes need about 98 MiB of
  admission, which is clamped to the viewer's 96 MiB, so they load only
  when nothing else is in flight.
- **Workspace.** The viewer also reserves about 45 MiB of the show
  workspace per notes request at scale 2, and refuses the notes ("Notes
  could not be loaded") when there is less.

**Audit.**
- `notes_deliveries (sid, unit_index, scale, chars_drawn, at)`: one row per
  request that passes the checks and the layout plan (`chars_drawn: 0` for
  empty notes), durable before the draw. A refusal before that step (token,
  `can.notes`, unit, scale, rate, plan) writes none; a failure after it (the
  draw, the forensic mark, the frame cap) is still refused but keeps the row,
  so a row records a planned request, not a delivery. Delivery is
  `notes_marks` (with the forensic mark on).
- With the forensic mark on, `notes_marks` records each marked image, so a
  leaked notes image traces like a slide (`detect --notes`).
- `services` gains a `notes` column. A store from before Stage 3c is
  migrated with `ALTER TABLE`; its older rows read `notes: false`, which
  means "not recorded".

**Honest limits** (parent spec §19 item 12):
- notes have no text alternative for screen readers;
- a presenter can retype what the notes show (the marks trace screenshots,
  not retyping);
- hidden flags are fixed when the session opens.

## Presenting with animation (Stage 3, piece 4)

Spec: `docs/superpowers/specs/2026-11-14-streaming-s3-piece4-design.md`
(binding) and parent §12a; test map, parity table and measurements:
`docs/validation/streaming-s3-p4.md`.

**What it does.** A streamed deck presents with local mode's builds,
transitions, animations and Morph. The server prepares each animated slide
(the manifest marks it `units.list[i].anim: true`) as marked layer bitmaps
plus a per-slide show plan (`OVSP`). The browser plays them on the shared
show driver. No package, shapes or text runs reach the browser, and the
browser never renders the file itself. A step the server cannot prove
safe to play from layers (spec §6) plays as server-composed, marked
keyframes at 15 fps (`composited`). A slide it cannot plan plays its
piece-3 still.

**Wire** (client → server, with `reqId` and `token`):

| message | answer |
|---|---|
| `{ type: 'show-plan', unit, scale, motion }` | `show-plan-start { unit, messages, decodedBytes }`, then `messages` SHOW_PLAN (kind 6) messages: the plan record (tag 1), the entry frame (tag 3), the layers in z order (tag 2) |
| `{ type: 'show-track', unit, step, scale, motion }` | `show-track-start`, then the step's keyframes (tag 4) |
| `{ type: 'show-morph', from, to, fromStep, scale, motion }` | `show-morph-start`, then the Morph record (tag 5), then its layers (tag 2), or, for a composited Morph, its keyframes (tag 4) |

- `scale` is 1 or 2, and `motion` is `'full'` or `'reduced'`.
- Each kind-6 payload is `u8 tag` + body. An asset body is `u32 LE unit`
  + `u32 LE assetId` + the UNIT_RASTER body.
- A refusal is one `{ reqId, type: 'error', code }` and nothing more.
- A slide's diagnostics ride its plan record (`diagnostics`, e.g.
  `cmd-dropped`, `link-withheld`). A Morph pair's diagnostics
  (`morph-composited` with its `reason`) and an unmarked layer
  (`forensic-unmarked`, `layer-capacity`) also come as
  `{ type: 'diag', code }` text on the same `reqId`, before the `*-start`.

| code | when |
|---|---|
| `still` | the slide cannot be planned safely, for example a trigger slide whose triggers move geometry, an unproven autoplay, or layers that cannot be shipped. Play the piece-3 still. |
| `show-limits` | over 64 steps, or over 128 text-build items. Play the still. |
| `show-budget` | the slide exceeds its classification budget (4,096 compositions) or its byte budget. Play the still. |
| `show-plan-timeout` | the build exceeded its 10 s deadline. Play the still, or cut the step for a track (a Morph track plays the fade). Refusals are cached. |
| `morph-fallback` | the Morph match itself is refused. Play the fade. |
| `invalid-unit` | out of range, hidden, not animated, a bad step or Morph pair, or a Morph under `reduced` motion |
| `rate-limited` | over the `'unit'` rate, or the render pool is full |
| `policy-refused` | not a deck, a bad scale, motion or token, or an audit write failure |

**Charging (owner decision 2).** Each of these is one charged `'unit'`
send:

- a slide bundle, however many messages it has;
- a composited step's keyframe track, fetched just in time (D4);
- a Morph pair.

No new rate class is added: 60 per minute, and a third breach inside 60 s
closes 4008. The viewer holds every charged send to 48 in any 60 s. In
priority order, it keeps 2 sends back for tracks, 4 for Morph pairs and 8
for prefetch. A track it has no room for plays as a cut
(`step-deferred`). A late Morph plays the fade (`morph-late`). A held
arrow key slows fetching and never trips 4008. A revisit charges its
tracks and Morph pair again.

**Caps.**

- Per message, SHOW_PLAN is ≤ 8 MiB encoded and ≤ 32 MiB decoded. The
  plan record is ≤ 4 MiB, and one asset is ≤ 64 MiB decoded.
- Per slide: ≤ 128 layers (above that, every step is composited), ≤ 64
  steps (above that, the still), ≤ 512 track frames, ≤ 90 frames per track
  (a longer step plays its first 6 s, then cuts: `step-truncated`), ≤ 32
  hit rectangles per step, and ≤ 64 link regions.
- Per show: ≤ 128 MiB of decoded layers, tracks and plan records
  together.
- Every count over its cap rejects the whole record (`SHOW_PLAN_LIMITS`
  in `src/stream/show-plan.ts`).

**Marks.**

- Both marks are burned into every layer, keyframe and entry frame
  (`source-atop` on layers). No browser overlay replays them.
- A moving object's visible mark travels with it and is exact at every
  rest (owner decision 1).
- `animation.strictMarks: true` (`--strict-marks`, or `OV_STRICT_MARKS=1`)
  plays every moving step `composited` instead, with a page-anchored mark.
- The forensic mark is applied per session at send time, on the page
  basis cropped to each layer's rest bounds (D7). A layer too small to
  carry a mark ships unmarked and is audited `forensic-unmarked` with
  reason `layer-capacity`.
- Classification, the plan and the unmarked layers are cached per
  `(doc, policy, fingerprint, bucket, motion)`. Marked assets are cached
  with the mark settings as well (D6).

**Audit.** `show_deliveries (sid, unit_index, kind, asset_count, unmarked,
reason, at)`: one durable row per delivered bundle, track or Morph pair,
written before its messages go out.

**Diagnostics** a show can report: `step-composited`, `step-truncated`,
`step-deferred`, `trigger-cut`, `morph-late`, `morph-composited`,
`morph-fallback`, `show-budget`, `show-limits`, `show-plan-timeout`,
`link-withheld`, `preview-reduced`, `plan-stage-pressure`, `mark-rest`
and `cmd-dropped` (a `cmd` node's command payload is withheld; the node stays
in the timing tree, inert, so its timing and the click structure are local
mode's).

**Known differences from local mode** (each is in the validation doc):

- Link and trigger hit regions are static rectangles.
- Morph starts from a settled checkpoint (D11).
- A slide over 64 steps plays its still (D3).
- Marks travel with movers.
- Track frame `i` shows `(i + 1)/15` s, so it leads the clock by 1/15 s.
- A trigger slide plays from layers only with no dropped or masked
  pixels. Otherwise, or if any of its triggers moves geometry, it plays
  its still.
- A wipe (a masked draw) composites its step.
- A `cmd` node's command is withheld, but the node keeps its timing (inert).

**Fonts.** The show path (layers, keyframes, Morph assets) resolves fonts
through the pinned pack only (`showBackend`). An alias (`Calibri`, `Calibri
Light`, `Arial`, …) pins to its pack face, and a generic to its pack family. An
unknown family falls back to Liberation Sans, never a host face. The one
exception is Chinese, Japanese and Korean text, which the pack cannot draw: it
uses Noto CJK from the host. Units, print
and notes get the new `Calibri Light` alias, but still pin aliases only, so
an unknown family there can still reach a host face. That is a follow-up.

## Media in shows (Stage 3, piece 5: audio)

Spec: `docs/superpowers/specs/2026-11-17-streaming-s3-piece5-design.md`
(binding, with its amendments) and parent §12a.6; test map and
measurements: `docs/validation/streaming-s3-p5.md`.

**What it does.** A streamed show plays the deck's audio: shape audio,
narration, effect sounds and transition sounds, with local mode's timing,
commands and slide spans. The deck's media bytes never leave the server.
Each audio part is re-encoded by a sandboxed ffmpeg to AAC in M4A, without
any source metadata, and the encode is shared by every session of the
same document. Audio carries no mark.

**Video plays its piece-4 still, or its poster, until piece 6.** No video
byte is encoded or sent. A slide whose video end could change what is
drawn plays its piece-3 still (reason `media`), as in piece 4. Any other
video shows its poster and ends at its first live frame.

**Configuration** (read once at startup):

| variable | default | meaning |
|---|---|---|
| `OV_MEDIA` | `on` | `off` turns media off: no probe and no disk. Every record ships `refused: 'media-unavailable'`, and shows behave exactly as in piece 4. |
| `OV_FFMPEG` | `ffmpeg` on `PATH` | the ffmpeg binary. The floor is major version 6. |
| `OV_FFPROBE` | the `ffprobe` next to the resolved ffmpeg | the ffprobe binary, which measures durations. |

The startup probe runs several sandboxed capability probes:
- `-version` of ffmpeg and ffprobe, with a floor of major version 6;
- ffmpeg's encoder, decoder and demuxer lists, which must include the AAC
  encoder, the audio decoders and the demuxer allowlist (`mov`, `avi`,
  `wav`, `asf`, `mp3`);
- on macOS, a working `ps` RSS read for the watchdog;
- a capped-write check that the file-size limit really applies.
If any check fails, the manifest offers `can.media: false` and every
record is `media-unavailable`. The server still starts.

**Sandbox, per platform.** Every ffmpeg and ffprobe run has
`-protocol_whitelist file`, an explicit demuxer sniffed from the part's
first bytes, bounded `-probesize` and `-analyzeduration`, its own process
group (abort or the wall cap kills the group), and stderr capped at
64 KiB, which never reaches the client.

| platform | wrapper | limits |
|---|---|---|
| Linux | `unshare --user --map-root-user --net`, then `sh -c 'ulimit …'` | CPU seconds, a 2 GiB address space (`ulimit -v`), file size. Ubuntu 24.04 and later need `kernel.apparmor_restrict_unprivileged_userns=0` for the user namespace. Proven in CI. |
| macOS | `sandbox-exec -p '(version 1)(allow default)(deny network*)'`, then `sh -c 'ulimit …'` | CPU seconds and file size. macOS rejects `ulimit -v`, so an RSS watchdog reads the group's RSS every 100 ms and kills it above 1 GiB (owner ruling, D5). |
| anything else | none | fails closed: `can.media: false`. |

Neither wrapper confines file reads. Confinement comes from the inputs: the
part is staged into the server's 0700 media temp dir as a 0600 file, and
ffmpeg reads only that `file:` path through a fixed demuxer. Probes run on
the main thread at the render worker's request. The staged file must be a
regular file owned by the server's uid with one link. Its identity is
checked again just before the spawn and after the run.

**Wire** (client → server text, each ≤ 64 KiB):

| message | answer |
|---|---|
| `{ reqId, type: 'media-show', token, unit }` at show start | `media-show-ok { reqId, queued }`, or `media-refused { reqId, reason }`. The server queues the show's audio in slide order, from `unit` onwards, then the slides before it. |
| `{ type: 'media-cursor', unit }` on each slide change, at most one per 200 ms | none. A cursor outside `[current, next]` re-queues from `unit`. |
| `{ type: 'media-end' }` at show end (a socket close, expiry and revocation count as one) | none |
| `{ reqId, type: 'media-request', token, mediaId, unit? }` | `media-start { reqId, mediaId, contentType: 'audio/mp4', durationMs, bytes, chunks }`, then `chunks` MEDIA_CHUNK (kind 9) messages, or `media-refused { reqId, mediaId?, reason }` |

- A `mediaId` is a per-session HMAC of the use. Two sessions never share
  one, even when they share an encode. A request is checked against the
  session's own bound plan before the cache is consulted, so a foreign id
  or a cache key answers `invalid-media`.
- `unit` names the slide the use is on: one part can be playable on one
  slide and refused on another. Without it, the server looks on the
  cursor's slide (the last `media-show` or `media-cursor`) first, then
  searches the following slides cyclically, in show order, for the first
  one that uses that `mediaId` (a look-ahead request).
- Kind 9 is sent stored, never compressed, and every other kind stays
  compressed (D14). Each chunk carries 1 MiB − 64 B (D13). Chunks go out
  under the 4 MiB send high-water mark (`PRINT_SEND_HIGH_WATER`).

**Caps and refusals.**

| limit | value | refusal |
|---|---|---|
| audio duration | ≤ 30 min | `media-too-long` |
| output size | ≤ 32 MiB | `media-too-large` |
| encode wall time | ≤ 2 × duration + 30 s, then killed | `media-timeout` |
| concurrent encodes | 1 awaited key per session; ⌈cores / 4⌉ distinct encodes per server, queue 16; joiners take no slot | `media-busy` |
| encode cache | 2 GiB per server, shared; 256 MiB of referenced look-ahead per session | `media-busy` (`media-request` only) |
| not decodable, or not in the allowlist | — | `media-unreadable` |
| external link, online video | — | `media-linked` |
| ffmpeg absent, or `OV_MEDIA=off` | — | `media-unavailable` |
| kind 9 | ≤ 4 MiB encoded and decoded per message; a whole file ≤ 32 MiB, declared in `media-start` | the message is dropped before allocation |

The probe takes at most 2 s per part and 10 s per deck. Media on a hidden
shape or a hidden slide is never encoded or shipped.

**Rate.** Rate class `media`: 6 `media-request`s per minute per session
(`MEDIA_RATE_PER_MIN`). An overflow is refused `rate-limited` and never
counts toward 4008. The show's `unit` budget is untouched. The client
paces its own requests to the class.

**The shared encode cache.** It is keyed by `(docId, sourceHash,
encodeParamsSha, ffmpegVersion)`, with one encode per key; a second
request joins it.
- `docId` is an HMAC of the document's content, so two byte-identical
  uploads share one encode. Two different documents never share one.
- An entry with no references is deleted after 10 minutes idle
  (`MEDIA_IDLE_TTL_MS`).
- Revoking or closing a document, which happens when its last session
  leaves, deletes all its entries at once.
- `MediaServices.close()` at shutdown leaves the disk ledger empty.

**Audit.** `media_deliveries (sid, unit_index, media_id, kind,
source_hash, out_bytes, duration_ms, reason, at, ffmpeg_version,
encode_params_sha, cache_state)` has one row per delivery and per refusal of
an eligible use: a `mediaId` the session's own plan binds, on a slide that
uses it. A foreign or unknown id answers `invalid-media` with no row.
- `kind` is always `audio`.
- `cache_state` is `hit`, `joined` or `miss`. It is empty on a refusal
  that never reached the cache.
- The `services` row gains `media`.

**Client.** All media code loads lazily on the remote show path.
- The browser must accept `audio/mp4; codecs="mp4a.40.2"`. If it does
  not, the use is refused `media-codec` before any byte is asked for.
- A media end is computed on the show clock (begin + `durationMs`); the
  element's `ended` event never decides it.
- A failure after the plan was sent keeps that clock end: the node shows
  its poster and raises the notice (D4).
- A classifier still (`still`) that has audio plays its sounds through
  an inert, sound-only plan (`fallback: 'still'`). A still from
  `show-budget`, `show-limits` or `show-plan-timeout` stays silent.

## Spreadsheets (Stage 4)

An XLSX opens in one of two sheet modes, fixed at open by the HELLO's
`features`:

- **Units** (no feature): the Stage 3 path. Each page is a unit, with the text
  services above.
- **Tiles** (`sheet-tiles@1` or `sheet-view@1`): the server sends each sheet's
  layout (`sheet-layout`) and paints tiles on request (`tiles`). Unit and Stage 3
  text ops (`unit`, `search`, `select`, `copy`, `a11y`) are refused
  `unsupported-op` in this mode.

**Stage 4b, `sheet-view@1` only.** Selection, find, copy, screen-reader text and
sizing: `sheet-find`, `sheet-copy`, `sheet-a11y` (rate class `'text'`) and
`sheet-fit`, `sheet-resize` (rate class `'sheet'`). Sizes and the view state are
per session and never written to the file. Tile and 4b refusals add `stale-view`,
`hidden-target`, `coverage-unknown`, `view-state-limit` and `layout-too-large`.

**Stage 4c, `sheet-view@1` only.** Sort and filter on the server:
`sheet-sort`, `sheet-filter`, `filter-values` (the value list of a filter
menu), `range-detect` and `sheet-order`, and `sheet-cancel` to stop a sort or
filter in flight. The manifest then carries `sheetSort: 1` (and `typedFilters:
true` under `'full'`), and the browser offers sort and filter menus only when it
sees them. Under `visible-only`, a typed number, date or date-preset condition is
refused `filter-condition-refused`, and withheld cells sort and list as blank.
Pivot and control commands are refused `pivot-refused`, so the pivots of a
streamed workbook cannot be changed. The viewer-worker commands a stream
never serves are refused too: `prepareColumns` with `server-prepared` and `read`
with `stream-no-cell-data`. Other refusals: `stale-filter-values`,
`view-refused` (for example `reason: 'too-large'` when a sheet's sort data cannot
be prepared) and `cancelled`.

**Large workbooks.** A tiles open parses the workbook once, with saved values
(formulas are not recalculated at open), shares one style object per cell format
(`parseXlsx`'s `shareCellStyles`) and reads the large sheet XML once. On the
measured one-million-row fixture under `visible-only`, in a Linux container, an
open went from more than 20 s to about 6 s. The open must finish inside the
pool's open deadline (`openDeadlineMs`, default 30 s), or it is refused.
Records: `docs/validation/large-open-speed-a.md` to `-d.md`.

Spec: `docs/superpowers/specs/2026-11-22-streaming-s4-design.md` ("As built"
sections). Validation: `docs/validation/streaming-s4a.md`, `streaming-s4b.md`,
`streaming-s4c.md`.

## Image format: lossless WebP (`raster-webp@1`)

A browser that lists `raster-webp@1` in its HELLO `features` gets its page images (`UNIT_RASTER`) and sheet tiles
(`XLSX_TILE`) as lossless WebP. Every other session gets PNG, as before. Print pages, notes images and show-plan
layers are PNG in every session. A session is sent the PNG of the same pixels when the WebP would be larger
(noisy content at the fast setting), so no page is refused at its frame cap that fits as PNG; the browser accepts
either form. The viewer asks for the feature only
after it has decoded a one-pixel lossless WebP.

**Memory.** One encode needs a WebAssembly heap of about 6.7 times the image's RGBA (measured: 23 MiB for
816 × 1056, 88 MiB for 1632 × 2112, 198 MiB for 2448 × 3168). The admission estimate for a WebP job counts it
(`webpEncodeEstimate`: nine times the RGBA in all), and a worker drops an encoder whose heap has grown past 32 MiB as
soon as its encode ends, so the memory is held only while the job that is charged for it runs. An image whose estimate
is over the per-job limit (the per-session admission, 128 MiB: about 3.7 megapixels) is sent as PNG, exactly as for a
session that did not ask, and is never refused. So sheet tiles, slides, and Letter and A4 pages at scale 2 (3.4 to
3.6 megapixels, charged about 120 MiB) go out as WebP; a Legal page at scale 2 (4.4 megapixels) goes out as PNG.

The per-session admission was 96 MiB before 0.16.0. It was raised for these encodes, so one session can now hold a
quarter of the 512 MiB render reservation where it could hold 3/16, and four page-size WebP encodes run at once
where nine PNG encodes did; further ones queue.

- **Same pixels.** The WebP decodes to the RGBA the PNG would hold, byte for byte, transparent pixels included
  (`test/raster-webp.test.ts`). The visible mark and the Layer-1 mark are applied before the encode, exactly as for
  PNG, and the delivery record still holds the SHA-256 of the canonical PNG, so `detect` is unchanged.
- **Where it is made.** In the per-session encode job that already decodes the canonical PNG to add the Layer-1
  mark: the job now ends in a WebP encode instead of a PNG encode. A session without the forensic mark has its
  canonical PNG transcoded once, and sessions that share the canonical raster share that result for as long as the
  render cache keeps the PNG.
- **The encoder** is libwebp compiled to WebAssembly (`@jsquash/webp`, Apache-2.0), at method 0 and quality 80
  (`src/mark/webp.ts`). For lossless data quality means effort: above 75 the encoder looks back over the whole image
  for repeats, which is what finds repeated letter shapes and the repeated visible mark.
- **What the browser checks.** Only the simple lossless container is accepted (`RIFF`/`WEBP`/one `VP8L` chunk filling
  the file, of the declared size), so no metadata chunk can ride along, and only in a session that asked for it
  (`src/stream/raster.ts`).
- **Framing.** A WebP body is framed at gzip level 0 (stored blocks in the same gzip wrapper): deflate finds nothing
  in WebP data.

Measured on this build with both marks on (`scripts/stream-compress/README.md`): a page image is about 60 % of its
PNG size on the wire and a sheet tile 34 to 47 %; the encode job takes 63 to 86 ms per megapixel against 140 to 156.

## Validation records

Per stage, in `docs/validation/`: `streaming.md` (overview),
`streaming-s1.md`, `streaming-s2.md`, `streaming-s2b.md`,
`streaming-s2c-measure.md`, `streaming-s3a.md` (text), `streaming-s3b.md`
(print), `streaming-s3c.md` (present), `streaming-s3-p4.md` (animation),
`streaming-s3-p5.md` (audio), `streaming-s4a.md`, `streaming-s4b.md`,
`streaming-s4c.md` (sheets) and `large-open-speed-a.md` to `-d.md`.

## The browser side (Stage 1d)

```tsx
<OfficeFile
  data={{ kind: 'stream', url: 'wss://viewer.example.com/stream?doc=…', token }}
  streamFonts={{ baseUrl: '/officeview-fontpack' }}   // optional: serve fontpack/ here
  onStreamNotice={(n) => console.log(n.code)}         // manifest notices, face-missing, resumed, unit-failed, session end codes
  streamClient={(s) => new WebSocket(s.url)}          // optional factory (the default)
/>
```

- **The mode is the branch.** A `StreamSource` (or a promise of one) never reaches `fetch` or a byte reader; the client code is a lazy chunk, so pages that only load files never download it, and local loads paint byte-for-byte as before (`docs/validation/streaming-s1.md`).
- **What a reader gets.** Rasters (protected) or replayed commands (audited relaxed sessions), painted at the scale bucket for the device pixel ratio. Since Stage 3a: a search bar (Ctrl/Cmd+F), drag-selection, select-all and copy (Ctrl/Cmd+A, Ctrl/Cmd+C) when the server grants `can.copy`, and a screen-reader text layer when it grants `can.textA11y` (see "Text services" above). All of it is answered by the server; the client builds no text index of its own. When both copy and a11y are off, the view says "text unavailable in this viewing mode" once. Since Stage 3b and 3c: print, and presenting a deck (see "Printing" and "Presenting" above). There is no zoom. The host `watermark` prop is ignored (the server bakes the mark); print follows the server's `can.print`.
- **Spreadsheets (`streamSheets`).** Unset (the default), the client asks for `sheet-view@1`: a Stage 4b server streams an XLSX as server-painted tiles with selection, keyboard navigation, resize and auto-fit, find, copy and screen-reader text, all answered by the server; a Stage 4a server ignores the feature and streams Stage 3 units, with their search and copy. `streamSheets: 'tiles'` sends `sheet-tiles@1` only, Stage 4a's opt-in: tiles with **no** selection, find, copy or a11y text, even on a 4b server, so drop the option to get 4b. `streamSheets: 'units'` asks for no feature and always gets Stage 3 units. Spec: `docs/superpowers/specs/2026-11-22-streaming-s4-design.md` ("As built (4b)").
- **Sort and filter (Stage 4c).** A 4c server adds `sheetSort: 1` to the `sheet-view@1` manifest (and `typedFilters: true` under `'full'`). The client then sorts, filters by values and detects the range on the server through four ops: `sheet-sort`, `sheet-filter`, `filter-values` and `range-detect`. `sheet-order` refetches the current order, and `sheet-cancel` stops a sort or filter in flight. Tiles, find, copy and text follow the session's view. Under `visible-only`, a typed number, date or date-preset condition is refused (`filter-condition-refused`), and withheld cells sort and list as blank. A 4b server sends no `sheetSort`, so the client offers no sort or filter menus. Validation: `docs/validation/streaming-s4c.md`. The browser cases run in the `stream-4c` project of `bun run test:browser:stream`. Spec: `docs/superpowers/specs/2026-11-22-streaming-s4-design.md` ("As built (4c)").
- **Fonts.** The font pack is **not** in the npm package. Protected sessions need no fonts (every unit is a raster). For relaxed sessions, serve `fontpack/` (`pack.json` + TTFs) and pass `streamFonts.baseUrl`; each face is hash-checked against the manifest before it is registered, and any face that is missing, unverifiable or not hashed within 1.5 s is reported missing, so its units arrive as rasters.
- **Drops.** An abnormal drop (1001/1006) resumes the same session for up to 30 s (`detachGraceMs`, capped by the token's `exp`); the scroll position is untouched and pending units are re-requested. A terminal close (revoked, expired, oversized frame, …) shows "Viewing session ended (<code>)" and calls `onStreamNotice` with that code; recovery is a host re-open.
- **Test harness.** `bun run test:browser:stream` runs `tests/browser/stream-viewer.spec.ts` against `server/test/app.ts`, which adds test-only controls (drop / revoke / oversize) on a separate port.

## Region (`OV_REGION`)

`OV_REGION` sets the regional settings every workbook is read with: its
built-in date, time and currency formats, separators, month and weekday names
and text dates, as the viewer's `region` option does for a local file. It
takes one of `en-US` (default), `en-GB`, `zh-TW`, `zh-CN`, `zh-HK`, `ja-JP`,
`ko-KR`, `de-DE`, `es-ES`, or a tag near one (`ja`, `zh-Hant`); any other value
is a startup error. The setting is server-wide and part of every document's
layout fingerprint, so changing it never serves a page cached under another
region.

## Office equations (`OV_OFFICE_MATH`)

`OV_OFFICE_MATH` (`0` or `1`, default `0`; any other value is a startup
error) draws Office equations as math instead of their linear text: Word
equations (`m:oMath`, `m:oMathPara`), and the equations in PowerPoint and
Excel text boxes. The pool's workers lay them out natively in STIX Two Math,
which they read from disk. Search, copy and screen readers still use the
linear text. An equation that cannot be laid out, or a font that cannot load,
keeps the linear text in Word and reports `math-linear-fallback`.

PowerPoint and Excel decide per shape. A shape whose equations can all be
drawn is drawn natively. Otherwise it keeps what Office saved for it: the
fallback picture in PowerPoint and, in Excel, the linear text of its fallback
shape (Excel writes no picture). Each slide or sheet with such a shape reports
one `math-picture-fallback` diagnostic. Shapes with vertical or warped text
and equations too wide for their box (Office wraps those) keep the fallback; an
equation with no saved picture is skipped as before. The sheet tiles of the
streaming sheet viewer and a streamed slideshow draw them as the pages do.

The value is part of every document's layout fingerprint, so changing it never
reuses a layout made with the other setting.

## Python cells (`OV_PYTHON`, `OV_PYTHON_RUNNER`)

Off by default. A workbook with Python in Excel cells then shows the results
the file saved, and nothing is run.

**Not for production yet.** The sandbox has automated escape tests, on a
Firecracker host and on a Kubernetes cluster, but its isolation has not been
reviewed by a second person. Use it on a test deployment only.

`OV_PYTHON` is `off` (default), `missing` (a Python cell with no usable saved
result is run) or `always` (every Python cell is run). `OV_PYTHON_RUNNER` is
the absolute path of the Unix socket of the runner service, `ov-pyrunner`
(`src/python/pyrunner.ts`). A mode other than `off` with no runner is a
startup error: the stream server never runs workbook code itself, and neither
does the browser.

What a viewer sees:

1. The first viewer of a workbook gets the saved results and the notice
   `python-running`. The run belongs to the workbook, not to the session: it
   goes on if that viewer leaves, and at most two are prepared at once.
2. When the run ends the session is sent one message,
   `{ "type": "python-state", "state": "ready" | "saved" }`. On `ready` the
   viewer opens the document again; on `saved` nothing changed, and the
   notice becomes `python-not-run`.
3. A workbook shown with a run's results is a document of its own, with its
   own `docRef`, so nothing rendered from the saved workbook is served for it.
   Its notice is `python-ran`, or `python-partial` when the run ended early or
   a cell that ran still shows its saved result. The formulas that read a
   Python cell are recalculated.
4. Results are kept in memory per workbook and content policy (256 MiB, least
   recently used first out), and later viewers get them at once. A run that
   reached no sandbox is tried again by the next open.

What a script may read: only the workbook as that content policy shows it.
Under `visible-only` the hidden sheets, rows and columns are not there, and a
cell that lies under a drawing (one whose value search and copy also
withhold) cannot be read: `xl()` raises an error for a range that takes one
in, and for any range on a sheet whose coverage cannot be worked out. The
script is never handed a blank in such a cell's place.

Who gets fresh results: a workbook, opened by a client that lists the
`python@1` feature (the viewer sends it with the sheet features), for a
viewer whose `authorize` decision does not say `policy.python: false`.
Everyone else gets the saved results and `python-not-run`. `policy.python`
can only narrow: `true` does not turn Python on where `OV_PYTHON` is `off`.

Limits, all enforced outside the sandbox: a run may read 2 million cells and
about 10 MB of cell values; one cell has 15 seconds and a run 30; the
results of one run are held to 64 MiB. A read past the input limit is an
error in that script. A run cut short leaves the cells it reached with their
fresh results and the rest as saved.

The audit row of a session (`python`) records what it was shown and, for
fresh results, the run: mode, sandbox kind, version and image, the number of
cells that ran, were replaced, failed and differ from the saved results, the
time, and why it ended early. It holds no script text and no cell value.

### Python cells on Kubernetes (`ov-pyrunner --kubernetes`)

On a cluster the runner starts no sandbox itself. Each run is one pod, made
under a sandboxed RuntimeClass (Kata Containers for a microVM, or gVisor),
spoken to over its attached standard input and output through the Kubernetes
API, and deleted when the run ends. A pod is never used twice. The pod has no
service account token, no environment, a read-only root, 64 MiB of
memory-backed scratch, 512 MiB of memory, one CPU, and a NetworkPolicy that
lets nothing in or out.

The runner is a second container in the stream server's pod, under its own
user, sharing only the directory that holds its Unix socket. Its service
account's token is mounted into the runner's container alone (a projected
volume; the pod itself has `automountServiceAccountToken: false`), so the
stream server holds no cluster rights and the runner holds none of the
server's settings.

| Setting | Meaning |
| --- | --- |
| `OV_PYRUNNER_NAMESPACE` | The namespace sandbox pods are made in. |
| `OV_PYRUNNER_RUNTIME_CLASS` | The RuntimeClass of every sandbox pod. |
| `OV_PYRUNNER_POD_IMAGE` | The sandbox image (`python/sandbox/Dockerfile`), by digest: `name@sha256:...`. A tag is refused. |
| `OV_PYRUNNER_NODE_POOL` | `label=value`: the label of the nodes kept for sandbox pods, which must also carry it as a `NoSchedule` taint. |
| `OV_PYRUNNER_GVISOR_VERSION` | For a gVisor RuntimeClass only: the `runsc` release on those nodes. A cluster cannot be asked for it. |

`deploy/kubernetes/python-sandbox.yaml` holds the namespace, the runner's
rights, the NetworkPolicy, a quota and an admission policy;
`runtimeclass-gvisor.yaml` is an example RuntimeClass. The runner checks the
cluster when it starts and exits with code 78 and the reason when:

- the RuntimeClass is missing, or its handler is not `kata`, `kata-*`,
  `runsc` or `gvisor` (an ordinary container runtime shares the node's
  kernel, and a name nobody checked is not trusted);
- gVisor's declared release is missing or older than the minimum;
- the namespace does not enforce the `restricted` Pod Security Standard;
- the node pool is empty, or one of its nodes lacks the taint;
- no NetworkPolicy denies the sandbox pods all traffic in and out;
- the runner's own account may read Secrets there, or make pods in another
  namespace;
- any of these could not be read.

`--kubernetes` takes no other sandbox flag: nothing trades the cluster's
sandbox for a weaker one.

A sandbox pod must have no network device but loopback. A NetworkPolicy is
put in force some time after a pod starts (in CI a pod reached the internet
in its first moments, with the policy in place), so the policy is only the
second layer: the pod's first program, `pod-init`, checks the devices before
it starts the run, and refuses to run when there is one. Set the sandbox
runtime on the sandbox nodes to give pods no network: for gVisor,
`network = "none"` in the `runsc.toml` the containerd runtime entry names
(`kind-gvisor.sh` shows both files). Kata Containers has not been tried here.

What the runner cannot check, and the deployment must provide: a network
plugin that enforces NetworkPolicy; the admission policy of
`python-sandbox.yaml`, which makes the API server refuse any pod in the
sandbox namespace that is not a sandbox pod, whoever asks; the kubelet's pod
process limit (`podPidsLimit`) on the sandbox nodes; and the image pulled to
those nodes ahead of the first run, so that no run waits for a download.

`python/sandbox/kind-gvisor.sh` makes such a cluster on one machine (kind,
with gVisor on the sandbox node). CI runs the escape tests there as the
runner's own service account: no network, no token, nothing written outside
scratch, limits held, pods gone after a run, and the runner's account and
the namespace refusing everything else.

Not yet: a picture or an object from a fresh run (the cell keeps what the
file saved); charts and sparklines that read Python cells (drawn from the
saved results); tables, defined names and connections through `xl()`.
