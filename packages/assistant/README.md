# @officeview/assistant

Tools that let a language model read and move an [officeview](https://github.com/julianshen/officeview) viewer. You
give the tool definitions to your model, and when it calls one you pass the call to `run`. The package makes no model
call itself, has no runtime dependency and works with any provider that takes JSON Schema tool definitions.

```ts
import { createDocumentTools } from '@officeview/assistant'
const tools = createDocumentTools(viewerRef)            // ref to <OfficeDoc> or <OfficeFile>
const result = await tools.run('get_text', { page: 2 }) // tools.definitions: [{ name, description, input_schema }]
```

`viewerRef` is any `{ current: OfficeViewerHandle | null }`, for example a React ref passed to `<OfficeDoc ref>` or
`<OfficeFile ref>`. Install it next to `officeview` (peer dependency, `>=0.13.0`).

Call `tools.dispose()` when the page drops the tools object or makes a new one (for example because its options
changed). It removes the tools object's listener from the viewer, ends a `slideshow start` that is waiting for the
person with `needs-user` (aborting the hook's `signal`), and makes every later `run` answer `disposed`. Calls still
waiting for their turn or for the viewer answer `disposed` at once.

## Tools

Page, slide, match and sheet numbers count from 1, in inputs and results. Slide numbers are the deck's, with hidden
slides counted (on a local deck, or a stream served with every slide; see the `requestSlideshow` section). A sheet is named by `sheet` (its name) or `sheet_number`. A workbook streamed in units mode
(`streamSheets: 'units'`) has print pages, not named sheets: results label its places `page`, and `get_cells` and sheet
targets answer `not-supported` there.

| Tool | Input | Result | Cost |
| --- | --- | --- | --- |
| `get_outline` | `{}` | `{ kind, count, copy_allowed, headings?: [{ level, text }], titles?: [{ slide, text }], sheets?: string[], hidden?: number[], truncated }`; `hidden` lists a deck's hidden slides (empty when none), also when copying is off | reads text |
| `get_text` | exactly one of `page` or `slide`; `offset?`, `reveal?` | `{ page \| slide, text, truncated, next_offset?, total_chars? }` | reads text; moves the view only with `reveal: true` |
| `get_cells` | exactly one of `sheet` or `sheet_number`; `range` (`A1:D20`); `reveal?` | `{ sheet, range, cells: [{ ref, text }], unavailable?: string[], truncated }` | reads text; moves the view only with `reveal: true` |
| `search` | `query`, `case_sensitive?` | `{ query, total, truncated, matches: [{ match, page \| slide \| sheet_number, sheet?, cell?, snippet? }] }` | reads text and moves the view (matches are highlighted) |
| `show_match` | `match` | `{ match, page \| slide \| sheet_number, sheet? }` | moves the view |
| `go_to` | exactly one of `page`, `slide`, `sheet` or `sheet_number` | `{ kind, page \| slide \| sheet_number, sheet?, cell?, count, presenting }`; during a slideshow it moves the view behind the show and reports the show's slide (use `slideshow` `go_to` to move the show) | moves the view |
| `slideshow` | `action`: `start`, `next`, `previous`, `go_to` (needs `slide`) or `exit`; `slide?` | `{ slide, presenting: true, already? }`, or `{ presenting: false }` after `exit` or when `next`, `previous` or `go_to` ends the show | moves the view |

`run` resolves with the result or with an error object `{ error, message, retry? }`. It does not reject for anything a
model or a document can cause: unknown tools, bad input and viewer failures all come back as error objects you can
hand straight back to the model.

Error messages are written for the model. A viewer message that names a page, slide, match or sheet number is
rewritten to the 1-based numbers the model used, and every message is cut to 400 characters.

## Caps

| Limit | Default | What it caps |
| --- | --- | --- |
| `textChars` | 8000 | characters per `get_text` call; continue with `offset: next_offset`. At least 2, so a surrogate pair always fits; a lower value is raised to 2 |
| `searchMatches` | 20 | matches per `search` call (`total` still counts all) |
| `snippetChars` | 160 | characters per search snippet, and per heading or slide title in `get_outline` (cut with `…`) |
| `cells` | 500 | cells per `get_cells` call, and references in its `unavailable` list (only those before the cut are kept) |
| `outlineItems` | 200 | headings, slide titles, sheet names and hidden slides in `get_outline`, each list on its own |
| `slideshowStartMs` | 120000 | how long `slideshow start` waits for the person |

Override any of them: `createDocumentTools(viewerRef, { limits: { textChars: 4000 } })`. Values are rounded down to
whole numbers; a value that is not a finite number of at least 1 is ignored, and `slideshowStartMs` is capped at
2147483647 (the longest timer delay). The tool descriptions quote the values in force. A result that was cut says `truncated: true`.

## Errors

| Code | Meaning |
| --- | --- |
| `unknown-tool` | No tool has that name. |
| `bad-input` | The input does not match the schema (the message names the field), or an `offset` is past the end of the text. |
| `no-viewer` | The ref is empty: no viewer is mounted. |
| `not-ready` | The viewer is still loading (or `OfficeFile`'s load failed or it unmounted while `controller()` waited), or a show has not finished closing 2 seconds after `exit`. Carries `retry: true`. |
| `rate-limited` | A streamed document's server asked for a pause. Carries `retry: true`. |
| `quota-exhausted` | A streamed document's copy quota is used up. |
| `viewer-error` | The viewer failed in a way that has no code; the message is the failure's own. |
| `busy` | 8 calls that move the view are already waiting. |
| `disposed` | The page called `dispose()` on this tools object; it has to create a new one. |
| `needs-user` | `slideshow start` needs the person: there is no `requestSlideshow` hook; the hook resolved `'dismissed'`, did not settle within `slideshowStartMs`, or rejected with `gesture-required`, `cancelled` or no code; or it resolved `'started'` and no show appeared within about a second. |
| `not-a-presentation` | `slideshow` on a document or sheet. |
| `not-presenting` | `next`, `previous`, `go_to` or `exit` with no show running, or a show that ended during the call. |
| `no-such-page` | The page or slide does not exist. For `slideshow go_to`, also a hidden slide or one outside the show's range. For `slideshow start`, a slide past the deck's end, or a hook that rejected with `invalid-slide`. |
| `no-such-match` | No match with that number in the last search. |
| `search-changed` | The person changed the search while the call ran, or since the match numbers were given; search again. The message is the tool's own and never quotes the person's query. |
| `document-changed` | Another document was opened (or this one closed) after the call was made, while it waited in the queue or ran; the call did nothing more. Also a streamed document whose session ended. |
| `text-unavailable` | The document does not allow copying text, or the streamed policy withholds it. |
| `not-supported` | This viewer cannot do that. |
| `not-moved` | The view could not bring the target into sight: the viewer has no height (or no room to scroll), the person moved the view during the call, another match was made active during the call, the target page is as close as the view can scroll but another page stays current, the sheet could not be shown, or the cell is hidden. |
| `empty-query` | The search query is empty. |
| `bad-query` | The search query is longer than a streamed document's server accepts. |
| `not-a-spreadsheet` | `get_cells` or a sheet target on a document or deck. |
| `no-such-sheet` | No sheet with that name or number. |
| `bad-range` | The range is not an A1 cell or range. |
| `too-large` | The text is over a streamed document's copy limit. |
| `sorted-view` | The sheet is sorted in the view, so a range is not one block of it; the person has to clear the sort. |
| `not-presentable`, `already-presenting`, `load-failed`, or any other string | A `requestSlideshow` hook rejected with an error whose `code` is this string. The three listed are the other `SlideShowError` codes `present()` can reject with; `gesture-required` and `cancelled` answer `needs-user`, and `invalid-slide` answers `no-such-page`. |

Only `not-ready` and `rate-limited` carry `retry: true`.

## A tool loop

Written against a generic `callModel(messages, tools)` that returns either text or a list of tool calls. Adapt the
message shapes to your provider.

```ts
import { createDocumentTools } from '@officeview/assistant'

type ToolCall = { id: string; name: string; input: unknown }
type Reply = { text?: string; toolCalls: ToolCall[] }
declare function callModel(messages: unknown[], tools: unknown[]): Promise<Reply>

export async function ask(viewerRef: Parameters<typeof createDocumentTools>[0], question: string): Promise<string> {
  const tools = createDocumentTools(viewerRef)
  const messages: unknown[] = [{ role: 'user', content: question }]
  for (let turn = 0; turn < 10; turn++) {
    const reply = await callModel(messages, [...tools.definitions])
    messages.push({ role: 'assistant', content: reply.text, toolCalls: reply.toolCalls })
    if (reply.toolCalls.length === 0) return reply.text ?? ''
    // Calls that move the view run one at a time in this order; reads run alongside.
    const results = await Promise.all(reply.toolCalls.map((call) => tools.run(call.name, call.input ?? {})))
    reply.toolCalls.forEach((call, i) => {
      messages.push({ role: 'tool', toolCallId: call.id, content: JSON.stringify(results[i]) })
    })
  }
  return 'Stopped after 10 turns.'
}
```

## Starting a slideshow

A browser starts a show only from a click, so the tools never call `present()`. Without a hook, `slideshow start`
answers `needs-user` and asks the model to have the person press Present. With a hook, your page shows a button:

```ts
const tools = createDocumentTools(viewerRef, {
  requestSlideshow: ({ from, signal }) => new Promise((resolve, reject) => {
    const button = showStartButton({
      // Runs in the button's click handler, so present() has the click it needs.
      onStart: () => {
        button.remove()
        const viewer = viewerRef.current
        if (!viewer) return resolve('dismissed')
        viewer.present({ from }).then(() => resolve('started'), reject)
      },
      onDismiss: () => {
        button.remove()
        resolve('dismissed')
      },
    })
    signal.addEventListener('abort', () => button.remove(), { once: true })
  }),
})
```

A rejected `present()` passed to `reject` reaches the model by its `SlideShowError` code (see the error table).
`signal` aborts when `start` stops waiting for the hook (it timed out, a show started another way, or another document
was opened), so the page can take its button down.

`from` is a 0-based deck index with hidden slides counted, which is what `present({ from })` takes on a local deck. On
a streamed deck `present` counts shown slides only, so a hook for a streamed deck maps `from` with the controller
outline's `hidden` list (0-based pages), read when the hook is asked so the click can call `present()` at once:
subtract the hidden pages below `from`. A hidden target cannot be presented;
reject with `{ code: 'invalid-slide' }`, which `start` answers as `no-such-page`. The demo's Tools panel
(`src/demo/ToolsPanel.tsx`) does this.

A stream server whose content policy serves only visible slides (the default) does not send hidden slides at all: the
deck's slide numbers then count only the slides served, `hidden` is empty, and `from` needs no mapping.

```ts
const { hidden = [] } = await (await viewer.controller()).outline() as { hidden?: number[] }
if (hidden.includes(from)) throw Object.assign(new Error('that slide is hidden'), { code: 'invalid-slide' })
const shownFrom = from - hidden.filter((page) => page < from).length
```

`start` waits up to `slideshowStartMs` for the hook. If it has not settled by then, or it resolves `'dismissed'`,
`start` answers `needs-user`, and a late `'started'` is ignored by that call. After `'started'`, `start` looks for the
running show for about a second and answers `{ slide, presenting: true }`. While it waits for the hook it also looks
for a running show every 250 ms; if the person started one another way (the toolbar, F5), `start` answers
`{ slide, presenting: true }` at once and aborts `signal`.

`start` checks `slide` only against the deck's slide count. On a local deck `present({ from })` starts on that slide
even when it is hidden, so `start { slide: <a hidden slide> }` answers `{ slide, presenting: true }`; `slideshow go_to`
refuses a hidden slide with `no-such-page`.

## Notes

- **Copy protection.** When the document does not allow copying (`allowCopy={false}`, a protected file, or a streamed
  document whose policy withholds text), no tool returns its text: `get_text` and `get_cells` answer
  `text-unavailable`, `search` returns matches without snippets, and `get_outline` reports `copy_allowed: false`.
- **Streamed documents.** Each `get_text` or `get_cells` call on a streamed document, continuations included, is one
  server copy operation: it counts against the copy quota and rate limit and is audited.
- **The viewer needs a height.** `go_to` and `show_match` scroll the viewer; a viewer with no height cannot scroll, and
  they answer `not-moved`.
- **One at a time.** Calls that move the view (`go_to`, `show_match`, `search`, `slideshow`, and reads with `reveal`)
  run one at a time in the order received. `slideshow start` holds that queue while it waits for the person.
- **The hook must not call `tools.run`** for a tool that moves the view: it would wait behind the `start` that is
  waiting for the hook.
- **One tools object per viewer.** The queue belongs to the tools object; two objects on one viewer do not wait for
  each other. A tools object also keeps one `document` listener on the viewer's controller for as long as it lives
  (moved to the new controller when the viewer hands out another) until `dispose()` removes it.
- **Pass `{}`, not `undefined`.** `run('get_outline', undefined)` answers `bad-input`.
- **A call stays with the document it was made on.** `run` notes which document is open when it is called, before the
  call waits in the queue, and starts acquiring the controller then. If the host opens another document, points the
  ref at another viewer, or the viewer goes away before or while the call runs, it answers `document-changed` and does nothing more; it never reads or
  moves the new document. A `slideshow start` that is waiting for the person aborts its hook's `signal` too. The first
  call of a tools object is bound to the document open when its controller is acquired; a swap the viewer reports at
  that moment may not count against it. When the host points the ref at another viewer, create a new tools object (or call
  `dispose()` on the old one): calls already queued may still run on the previous viewer until a new call acquires the
  new one.
- **Nothing is cached.** Each call reads from the viewer, so a revoked copy permission or a new page count is seen on
  the next call. A long page read in pieces is read again for each piece.

## License

MIT
