# @officeview/assistant

Tools that let a language model read and move an [officeview](https://github.com/julianshen/officeview) viewer. You
give the tool definitions to your model, and when it calls one you pass the call to `run`. The package makes no model
call itself, has no runtime dependency and works with any provider that takes JSON Schema tool definitions. An
optional React UI that puts an assistant next to the viewer is in `@officeview/assistant/ui` (see
[The assistant UI](#the-assistant-ui-officeviewassistantui)).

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

`from` is a 0-based deck index with hidden slides counted, which is what `present({ from })` takes on a local deck. A
viewer's controller can do the mapping for you: `controller.presentFrom?.(from)` returns the value `present()` takes on
either path, or a `no-such-page` error for a hidden slide on a stream (the `/ui` assistant uses it). By hand: on
a streamed deck `present` counts shown slides only, so a hook for a streamed deck maps `from` with the controller
outline's `hidden` list (0-based pages), read when the hook is asked so the click can call `present()` at once:
subtract the hidden pages below `from`. A streamed show cannot open on a hidden slide, so for a hidden target the hook
rejects with `{ code: 'invalid-slide' }`, which `start` answers as `no-such-page` (a local deck has no such limit; see
below). The demo's Tools panel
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

## The assistant UI (`@officeview/assistant/ui`)

An optional React UI for the tools: a pencil button over the viewer that opens a chat popover (or a docked panel). It
shows the agent's reply as it streams, a line for every tool step, a Stop button while a turn runs, and a "Start
slideshow" button when the agent asks for a show. You bring the agent (your model call); the UI makes no network request
and has no model or vendor SDK in it.

```tsx
import { useRef } from 'react'
import { OfficeFile, type OfficeViewerHandle } from 'officeview'
import { OfficeAssistant, type Agent } from '@officeview/assistant/ui'
import 'officeview/style.css'

const agent: Agent = async function* ({ message, history, tools, signal }) {
  // Call your model with message, history and tools.definitions; run its tool calls with tools.run(name, input);
  // yield the reply's text as it streams (or return a Promise<string> instead).
  yield `You said: ${message}`
}

export function Viewer({ file }: { file: Uint8Array }) {
  const viewer = useRef<OfficeViewerHandle>(null)
  return (
    <div style={{ position: 'relative' }}>
      <OfficeFile ref={viewer} data={file} theme="dark" style={{ height: '80vh' }} />
      <OfficeAssistant viewer={viewer} agent={agent} theme="dark" />
    </div>
  )
}
```

TypeScript users of `/ui` need `@types/react` installed (or `skipLibCheck`), because its declarations name React's
types. `react` and `react-dom` (`>=18`) are optional peer dependencies: `/ui` imports `react`, and `react-dom` for
the portal that puts the in-show assistant inside a running slideshow. Only `/ui` uses them, and the core
(`@officeview/assistant`) stays free of React. At run time `/ui` imports `react`, `react/jsx-runtime`, `react-dom` and
the core entry, so a page that uses both gets one copy of the tools.

Importing and server rendering touch neither `document` nor `window`; the stylesheet is injected in an effect.

### In a running slideshow

While a show of the viewer runs (local or streamed, full screen or in the window), the person can summon the assistant
into the show:

- **Summon.** Press `A` (no Ctrl, Alt or Meta, not typed into a text field), or move the pointer: a small menu button
  appears in the show's bottom-left corner, and its "Assistant" item summons too. The button hides after 3 s without
  pointer movement or when the pointer leaves the show, unless the pointer rests on it, and Tab reaches it. `A` during
  an IME composition does not summon. `A` also summons over a black, white or paused
  screen, and does not resume it. Without an `OfficeAssistant` (or any other `onSummon` listener) `A` does nothing and
  there is no menu.
- **What appears.** A 56 px pencil on a 64 px round button in the theme's surface colour (so it reads over any slide)
  in the show's bottom-right corner, and a callout above it: the title, the latest
  reply text or step line of the current or last turn (a polite live region), and the input with Send (Stop while a
  turn runs). It holds no history: the full conversation is in the popover or panel after the show, and a turn started
  in the show continues there. The input gets focus when the callout opens. The floating pencil and popover are hidden
  while the callout is up and come back after it.
- **Keys.** No key typed in the callout acts on the show: Space, N, P, digits, B or W type into the input. Agent steps
  (`slideshow next`, `go_to`) still move the show. `A` in the input types the letter.
- **Hide.** The callout's × ("Hide assistant"), a click on the in-show pencil, or `A` with focus outside the input (on
  the show or on a callout button) hide it. Esc in the input clears it when it holds text; Esc in an empty input (or on
  a callout button) hides the callout and gives focus back to the show, where a second Esc ends the show. A held Esc
  does that only once: its repeats are stopped until the key is released, the window loses focus, the show ends, or 1.5 s pass without a repeat. The in-show pencil is a button named for its
  action, then its state: "Hide assistant (thinking)".
- **Esc in full screen.** In a show presenting in the window, Esc works as above. In full screen the browser itself
  leaves full screen on Esc, and leaving full screen ends the show. While the callout is up in full screen, the
  assistant asks for [Keyboard Lock](https://developer.mozilla.org/en-US/docs/Web/API/Keyboard_API) on Esc
  (`navigator.keyboard.lock(['Escape'])`, Chromium browsers), so the first Esc reaches the callout; Chromium then leaves
  full screen on a held Esc instead. Elsewhere, or if the lock is refused, hide the callout with ×, the pencil or `A`.
  The lock is released when the callout hides, unmounts or the show ends.
- **Not in the presenter preview, captures or print.** The callout lives in the show's own layer (`ViewerShow.layer()`
  in `officeview`), which is never in the presenter window's audience preview, never in a captured slide (transitions)
  and never printed. While Presenter View is swapped in on a single screen (Alt+F5), the layer and the corner menu are
  hidden.
- **Docked.** With `placement="docked"` the panel stays beside a show presenting in the window while the in-show
  assistant is up; both show the same conversation, and a message sent while a turn runs is ignored.
- **One assistant per viewer.** Two would each open a callout in the show and share its Keyboard Lock.
- When the show ends with the callout open, the callout goes and the floating pencil comes back.

Hosts on an `officeview` older than the one that added `ViewerShow.layer()` and `onSummon()` get no in-show assistant:
the show then covers the assistant until it ends.

### Host rules

- **Floating needs a positioned box.** The floating pencil sits in the bottom-right corner of the nearest positioned
  ancestor, and the popover opens above it (`min(360px, 100% - 32px)` wide, `min(520px, 70%)` of the box tall, less when
  the box is short). Where the viewer has controls in that corner (its dock, zoom controls or worksheet tabs), the
  pencil rises to just above them, and the popover with it. Wrap the viewer and the assistant in a
  `position: relative` box. A docked assistant is a column you place; it fills its container's height.
- **Layers.** The pencil has `z-index: 4`, so the viewer's menus and dialogs open over it, and the popover has 20. A
  `z-index` on the assistant's `className` raises both over your own content, but the pencil then covers the viewer's
  menus too.
- **Pass the same `theme` to both.** The viewer sets its theme on its own root, which a sibling does not inherit. The
  assistant root is its own theme root: it takes `theme`, or copies the nearest ancestor's `data-ov-theme`, else uses
  `system`.
- **The viewer needs a height**, as for the tools: `go_to` and `show_match` cannot scroll a viewer sized to its content.
- **One assistant per viewer.** Each assistant has its own tools object, and two tools objects on one viewer do not wait
  for each other's moves.
- **`viewer` must be a stable ref** (from `useRef`, or `createRef` held in state). A different ref object starts a new
  conversation, so an inline `{ current: handle }` would start one on every render of the parent. A host that makes a
  handle point at a different viewer must remount the assistant (or give it a new ref); otherwise a "Start slideshow"
  prompt already open can start the new viewer at the old deck's slide index, and a show on the old viewer can settle
  the new viewer's open prompt as started.
- **A custom UI on `createAssistantSession`:** do not dispose the session from inside a show's own callbacks (its
  unsubscribe); the session may skip its last notification, so a custom UI can keep showing the old callout until its
  next update. `OfficeAssistant` replaces or unmounts its session itself and is not affected.
- **Changing `limits` starts a new conversation.** `limits` is compared by value, so an equal inline object is fine;
  a changed value recreates the session and the conversation is gone.
- **During a slideshow** the show covers the floating assistant; the person summons it into the show (see
  [In a running slideshow](#in-a-running-slideshow)).
- **A new `agent` or `onError`** is picked up for the next turn and does not restart anything.

### Props

| Prop | Type | Default | What it does |
| --- | --- | --- | --- |
| `viewer` | `{ current: OfficeViewerHandle \| null }` | required | The viewer's ref. A different ref object starts a new conversation. |
| `agent` | `Agent` | required | Your model call (see below). |
| `placement` | `'floating' \| 'docked'` | `'floating'` | A pencil button and popover, or a docked panel. |
| `theme` | `'light' \| 'dark' \| 'system'` | the nearest ancestor's `data-ov-theme`, else the theme of the viewer beside it, else `'system'` | The assistant's theme. |
| `accent` | `string` | the nearest ancestor's `data-ov-accent`, else the accent of the viewer beside it | The assistant's accent: one of the viewer's accent names, or `'custom'` with `customAccent`. |
| `customAccent` | `string` | – | The colour for `accent="custom"`, as `#RRGGBB`. |
| `locale` | `string` | the language of the viewer the assistant is in, else of the viewer beside it, else English | The language of the assistant's own text (see Languages). |
| `messages` | `Partial<AssistantMessages>` | | Your own text for some messages, by id. Keep the object the same between renders (`useMemo`). |
| `title` | `string` | `'Assistant'`, translated | The popover's or panel's heading; the input is labelled "Message to {title}". |
| `placeholder` | `string` | `'Ask about this document'`, translated | The input's placeholder. |
| `limits` | `Partial<DocumentToolsLimits>` | | Passed to the tools (see Caps). Compared by value. |
| `onError` | `(error: unknown) => void` | | Gets what the agent threw. It is never shown. |
| `open`, `onOpenChange` | `boolean`, `(open: boolean) => void` | uncontrolled | The popover's open state, when the host controls it. Ignored when docked (the panel is always shown). |
| `className` | `string` | | Added to the assistant's root. |

### Languages

The assistant's buttons, labels, step lines and notices come in American and British English, Simplified and
Traditional Chinese (Taiwan and Hong Kong), Japanese, Korean, German and Spanish. They were written and checked by
Claude, and no native speaker has reviewed them yet.

- **Beside a viewer you need to do nothing.** The assistant uses the language of the viewer (its `locale` prop) and
  follows a change. A viewer without one, or an `officeview` before 0.15, which has no languages, means English.
- `locale` sets the language yourself: `en-US`, `en-GB`, `zh-CN`, `zh-TW`, `zh-HK`, `ja`, `ko`, `de`, `es`, or a tag near
  one of them (`de-AT`). Any other tag gives English and a console warning.
- `messages` replaces single messages: `messages={{ 'ui.send': 'Ask' }}`. `AssistantMessages` types the ids and their
  arguments. While the package is below 1.0 an id may change in a minor version. `title` and `placeholder` win over both.
- Each language is a file of 11 to 14 KB, loaded when it is first used. Until then the text is blank for up to 3 seconds, then
  English. A file that fails to load leaves English.
- The agent's replies, the tools' names, descriptions, results and errors, and `describeStep` are not translated. To
  have the model answer in the reader's language, say so in your prompt.

### The `Agent` contract

```ts
type Agent = (turn: {
  message: string                     // what the person typed
  history: readonly AssistantMessage[] // earlier turns, oldest first
  tools: DocumentTools                // this turn's tools: definitions and run(name, input)
  signal: AbortSignal                 // aborts on Stop, on unmount, or when viewer or limits change
}) => AsyncIterable<string> | Promise<string>

type AssistantStep = { tool: string; input: unknown; result: unknown }
type AssistantMessage =
  | { role: 'user'; text: string }
  | { role: 'assistant'; text: string; steps: AssistantStep[]; status: 'done' | 'stopped' | 'failed' }
  | { role: 'event'; event: 'document-changed' }
```

- Yield text chunks as your model streams them, or resolve with the whole reply. The reply is shown as plain text: no
  HTML, Markdown or links, because a document can steer what the model writes.
- Every `tools.run` call through the turn's `tools` becomes a step, shown in the order it happened among the text.
  `result` is the tool's result as returned (already capped). An assistant entry's `text` is its text chunks joined.
- `signal` aborts only on Stop or when the conversation ends (unmount, or a new `viewer` or `limits`). A turn that
  ends `done` or `failed` does not abort it.
- **Stop** aborts `signal`, calls `return()` on your iterator (and never pulls it again), ends the turn `stopped` and
  disposes the turn's tools: later calls through them answer `{ error: 'stopped' }`, add no step and never move the
  view. The next turn gets fresh tools. A tool call the controller has already started (for example a search waiting
  for the text index) completes its own move after Stop; later calls do nothing. A show whose Start was clicked before
  Stop still opens, but nothing about it reaches the conversation.
- A "Start slideshow" prompt belongs to the viewer it was made for. If the ref points at another viewer by the time
  the person clicks, nothing is started, the prompt closes and `start` answers `needs-user`.
- An agent that throws or rejects ends the turn `failed` and shows "The assistant ran into a problem." The thrown value
  goes to `onError` only, because it may carry provider details. An agent that returns no text ends the turn `done`,
  showing only its steps.
- When the viewer opens another document, the conversation is kept and a `document-changed` event is added (shown as
  "A different document is open now"), so page numbers from earlier turns are not misread. A document change reported
  at the same moment the agent starts may place its divider after that turn; the turn's tool calls still answer
  `document-changed`.
- `slideshow start` puts up "Start slideshow" and "Not now" in the conversation. "Start slideshow" calls
  `viewer.present()` inside the click, so the browser allows full screen, on the right slide (streamed decks with hidden
  slides are mapped through the controller). "Not now" answers `needs-user`, shown as "You chose not to start the
  slideshow". A hidden slide opens on a local deck; on a streamed deck `start` answers `no-such-page` with no button,
  because a streamed show cannot open on a hidden slide. If `present()` fails after the click (for example
  `allowPresent={false}`: "presenting is turned off for this document"), focus returns to the input.

### From `history` to a chat message list

`history` is provider-neutral. A sketch that turns it into a generic list of chat messages with tool calls and results;
adapt the shapes to your provider:

```ts
import type { AssistantMessage } from '@officeview/assistant/ui'

type ChatMessage =
  | { role: 'user' | 'assistant'; content: string }
  | { role: 'assistant'; content: string; toolCalls: { id: string; name: string; input: unknown }[] }
  | { role: 'tool'; toolCallId: string; content: string }

export function toChat(history: readonly AssistantMessage[]): ChatMessage[] {
  return history.flatMap((m, turn): ChatMessage[] => {
    if (m.role === 'user') return [{ role: 'user', content: m.text }]
    if (m.role === 'event') return [{ role: 'user', content: '(A different document is open now; earlier page numbers may not apply.)' }]
    const ids = m.steps.map((_, i) => `t${turn}-${i}`)
    const note = m.status === 'done' ? '' : ` (this reply ${m.status === 'stopped' ? 'was stopped' : 'failed'})`
    const reply: ChatMessage[] = m.text + note === '' ? [] : [{ role: 'assistant', content: m.text + note }]
    if (m.steps.length === 0) return reply
    return [
      { role: 'assistant', content: '', toolCalls: m.steps.map((s, i) => ({ id: ids[i], name: s.tool, input: s.input })) },
      ...m.steps.map((s, i): ChatMessage => ({ role: 'tool', toolCallId: ids[i], content: JSON.stringify(s.result) })),
      ...reply,
    ]
  })
}
```

### Step lines

Each step is shown as one line written by the UI from the tool's name, input and result, for example "Searching for
'Q3 revenue'…", "3 matches for 'Q3 revenue'", "Reading page 2", "Went to slide 4", "Couldn't read page 2: copying
isn't allowed for this document". A line never includes document text: no snippets, headings, titles or cell text, only
numbers and what the model typed (a query, a range or a sheet name, cut to 60 characters). `describeStep(step, phase)`
is exported, so a host can reuse the same lines; it writes them in English.

### Pencil states

The pencil shows what the assistant is doing. Its accessible name (and the pencil button's name) follows the state, in the
assistant's language.

| State | When | Name |
| --- | --- | --- |
| `idle` | nothing is happening | Assistant |
| `listening` | the input has focus and text | Assistant is listening |
| `thinking` | a turn is running and no tool call is (a `pointing` or `unsure` hold from the last step shows first) | Assistant is thinking |
| `working` | a tool call is running | Assistant is working |
| `pointing` | a step that moved the view just finished (1.5 s), or "Start slideshow" is up | Assistant is pointing at something |
| `done` | a turn ended `done` and its last step did not fail (2 s, then idle); a stopped turn goes straight to idle, and a failed one shows `unsure` | Assistant is done |
| `unsure` | a step returned an error, or a turn failed or ended after a failed step (3 s, then idle); "Not now" on the slideshow prompt does not count as a failure | Assistant is unsure |

`<Pencil state size? point? label? />` is exported for hosts that build their own UI; `label` replaces its English
accessible name; `point` (`'left' | 'up' | 'down'`, default
`'down'`) says which side the rays turn to while the pencil is `pointing`, and the face stays upright. The drawing reads
down to 48 px; the docked header shows it at 32 px as a header icon, where the state is carried by its accessible name
rather than by the drawn cue. A standalone `<Pencil>` outside an assistant root uses the light defaults, so on a dark
page set `--ov-assistant-limb` and `--ov-assistant-ink` (see Theming). `createAssistantSession` is the headless session
the component uses.

The drawing is a yellow pencil with a coral eraser, a steel ferrule, visible wood and a graphite point, with a face on
the barrel and two short arms. Each state has its own drawn cue, so none relies on colour alone, and each still frame
reads on its own (that is what reduced motion shows):

| State | Still frame | Motion (none with reduced motion) |
| --- | --- | --- |
| `idle` | relaxed smile, arms at rest | every 9 s a short sway of 1–1.5° with a 1 px lift; a blink on a separate 7 s cycle |
| `listening` | eyes looking up, arms lifted a little, two listening strokes by the eraser | the strokes pulse in a 1.4 s loop |
| `thinking` | three rising thought dots | the dots rise and brighten in a staggered 1.4 s loop |
| `working` | the pencil leans over a small graphite scribble | a 2° lean, back and forth every 560 ms; the scribble traces in 1.1 s |
| `pointing` | short rays by the point, turned toward `point` (left, up or down); the pencil and its face stay upright | the rays pulse every 1.2 s; a change of `point` turns them over 320 ms |
| `done` | the smile becomes a check, and a star appears by the eraser | the star pops once (520 ms), then rests |
| `unsure` | concerned brows, a wavy mouth and a question bubble (a thoughtful question, not alarm) | the bubble fades in (200 ms); no loop |

### Theming

The assistant uses the viewer's tokens (`--ov-color-*`, `--ov-radius-*`, `--ov-text-*`, `--ov-font-*`,
`--ov-shadow-popover`, `--ov-control-height`), which the viewer's stylesheet (`officeview/style.css`) defines for each theme. Its root carries
`data-ov-theme-root` and `data-ov-theme`, so a host that re-brands the viewer by overriding the tokens on
`[data-ov-theme-root]` re-brands the assistant too. Without that stylesheet it falls back to the light defaults. Class
names start with `ov-assistant-`. The stylesheet is a string injected once per document as a `<style>` element; there
is no CSS file to import. A page with a strict Content Security Policy must allow that element in `style-src` (for
example `'unsafe-inline'`); there is no nonce option yet.

The pencil's own colours are custom properties you can set on the assistant or any ancestor:

| Property | Default (light / dark) | Draws |
| --- | --- | --- |
| `--ov-assistant-body` | `#f4c84a` / `#e8b931` | the barrel |
| `--ov-assistant-ink` | `#45392e` | the outlines and the face, drawn on the barrel |
| `--ov-assistant-glove` | `#ffffff` | the hands, the eye glints and the unsure bubble's fill |
| `--ov-assistant-limb` | `#45392e` / `#e4e4e7` | the arms, drawn on the host's surface |
| `--ov-assistant-accent` | `--ov-color-ring` (the viewer's accent; its lighter signal tier in dark), else `#d75353` | the rays, strokes, dots, star and bubble outline |
| `--ov-assistant-tip`, `-wood`, `-eraser`, `-metal` | `#39332e`, `#e8a95e`, `#e88991`, `#b9c0c5` | the graphite, the wood, the eraser and the ferrule |

Re-brand `--ov-assistant-body`, `--ov-assistant-ink` and `--ov-assistant-glove` together: the ink is drawn on the barrel
and the glove carries the ink on the bubble, so changing one alone can drop the contrast (the defaults are at least 6:1).
`--ov-assistant-limb` and the accent sit on the host's surface and should keep 3:1 against it.

Without `theme` or `accent` props the assistant follows a viewer: the one it is mounted in, else the one beside it (the nearest viewer under any of its ancestors, which is the documented layout). It takes that viewer's theme and accent, a custom accent's colours included, and follows what the reader picks in the viewer's Appearance popover, so the cue marks, the send button and the focus rings match without any token being set.

Accents need an officeview newer than 0.14.0. With 0.13.0 or 0.14.0 the assistant still follows the viewer's theme, but `accent` and `customAccent` change nothing, and the pencil's marks take the viewer's grey focus-ring colour. Set `--ov-assistant-accent` to colour them.

### Accessibility

- Everything works from the keyboard. The pencil button has a name and `aria-expanded`. Opening the popover focuses the
  input; Enter sends (Shift+Enter for a new line), and Esc closes the popover while focus is in the assistant. Closing returns focus to the pencil
  when focus was inside the popover; otherwise focus stays where it is.
- The conversation is a `role="log"` with `aria-live="polite"`. Send turns into Stop while a turn runs, on the same
  button, so focus stays put.
- The in-show callout is a non-modal `role="dialog"` named by its title; its latest line is a polite live region.
- With `prefers-reduced-motion: reduce` the pencil shows stills only, in the show and out, and the callout has no
  animation.

## License

MIT
