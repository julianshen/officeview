# Document tools and assistant for LLM agents: design

Status: draft for owner review, 2026-12-13.

## Intent

A developer who embeds officeview wants their own LLM agent to work with the open document: read it, find
things in it, and move the viewer while a person watches. Optionally the developer turns on a built-in
assistant: a chat box with an animated pencil character (an office helper in the spirit of the old Office
assistant, but our own character) that their agent speaks through.

officeview never calls an AI service. The developer brings the model, keys, and agent loop; officeview
brings the tools and, optionally, the UI.

## Goals (phase 1)

1. Tools any agent can use, described in plain JSON Schema (accepted as-is by the Anthropic, OpenAI and
   Vercel AI SDKs), with one `run(name, input)` that executes them against an open viewer.
2. Tools act visibly: navigation scrolls, search highlights, showing a match scrolls it into view, so a
   person watching can follow.
3. An optional assistant UI (`<OfficeAssistant>`) the developer wires to their agent with one function.
4. A pencil character with animated states that reflect what the agent is doing, designed by Codex.

## Non-goals (phase 1)

- Editing documents. officeview is a viewer; every tool reads or navigates.
- Calling any LLM provider, holding API keys, or shipping an agent loop. Examples may show one.
- Claude Desktop / MCP, and reading files with no viewer on screen. A later phase; the tool core is built so
  an MCP wrapper can reuse it.
- Advanced spreadsheet work (formulas, pivots, filtering) and chart data. Later phases.
- Speaker notes and zoom tools. Later.
- A voice interface during a full-screen show. Phase 2 (owner, 2026-12-13).

## Anti-goals (would make this a failure even if it works)

- The agent fights the person: reading moves the view, or a tool yanks the view back after the person
  scrolled. Reads are still by default; the person's own navigation always wins.
- A copy-protected document leaks its text to an agent.
- The main `officeview` bundle grows for apps that never use this (eager budget has ~1.9 KB headroom).
- Lock-in to one AI vendor or SDK.

## Approaches considered

1. Everything in the main library, enabled by an `assistant` prop. Simplest to adopt; every officeview user
   pays for chat UI and character art; does not fit the eager budget.
2. **Chosen (owner, 2026-12-13): a new `@officeview/assistant` package.** The main library gains a small,
   generally useful control surface on its `ref` handle; the new package holds tool definitions, the
   assistant UI and the pencil. Developers who want only tools import `createDocumentTools` and never load
   the UI.
3. Tools in the main library, UI in a package. Splits the LLM-facing pieces for little gain; definitions
   are small.

Character animation: SVG with CSS animation (chosen). No dependency, follows the viewer's light/dark
tokens, honours `prefers-reduced-motion`, and Codex can author it as code. Lottie would need a player
runtime and a design tool.

## Design

### Part A: a viewer controller in the main library

Today navigation, search and sheet state are private React state in three viewer paths: `LegacyOfficeDoc`
(docx/odt/rtf, pptx, default xlsx), `InteractiveSheetDoc` (interactive or worker-backed xlsx), and
`RemoteDocView` (streamed). The handle (`OfficeViewerHandle`, `src/components/present.ts`) has only
`present()`.

Add one method to the handle:

```ts
interface OfficeViewerHandle {
  present(opts?: PresentOptions): Promise<SlideShowSession>
  controller(): Promise<ViewerController>
}
```

`controller()` lazy-loads the implementation chunk, so the eager cost is one handle member per viewer path.
`ViewerController` (types exported from the main library; names are the builder's to refine):

- `outline()`: kind (`document` | `slides` | `sheets`), page/slide count, sheet names, slide titles, and
  document headings where the model has them.
- `text(target, { reveal? })`: plain text of one page or slide, via the existing text index and
  `textForRange`.
- `cells(sheet, range, { reveal? })`: displayed (formatted) cell text for an A1 range, capped (see Limits).
  Uses `cellDisplayText`; worker-backed workbooks read through their worker source.
- `search(query, { caseSensitive? })`: sets the viewer's own find state, so the matches highlight exactly as
  if typed in the find bar; returns a bounded list of matches with page/slide/sheet, a short text snippet
  around each, and a match number.
- `showMatch(n)`: makes match `n` active and scrolls it into view.
- `clearSearch()`.
- `goTo({ page } | { slide } | { sheet })`.
- `where()`: current page/slide/sheet and whether a slideshow is running.
- `on(event, fn)`: `navigate` (with `source: 'user' | 'controller'`), `search`, `slideshow` events, so the
  assistant can react and the agent can be told the person moved.

Requirements on the viewer paths:

- Page tracking and active-match reveal live in the lazy toolbar chrome today and do nothing when
  `showToolbar` is false. The controller must work with the toolbar hidden, so the scroll/reveal logic is
  reachable outside `VisibleChrome`.
- Controller actions are ordinary viewer actions: a person can keep using the find bar, scrolling and sheet
  tabs, and the controller reports what the person did rather than undoing it.
- What "the person wins" means (my call): reads never move the view. An explicit agent move (`goTo`,
  `showMatch`, slideshow steps) does move it, even if the person scrolled earlier in the turn: the agent was
  asked to move, and a watcher expects it to. Nothing ever moves the view back on its own. Search has a
  generation: if the person changes the find query after the agent's `search`, `showMatch` returns
  `search-changed` rather than acting on the person's matches. In a running show, key presses and agent
  steps simply apply in the order they arrive; tools report the slide the show ended on.

### Part B: tools (`@officeview/assistant`)

```ts
const tools = createDocumentTools(viewerRef)   // ref to OfficeDoc or OfficeFile
tools.definitions  // [{ name, description, input_schema }]
await tools.run(name, input)  // → JSON-serialisable result, never throws for tool errors
```

Phase 1 tools:

| Tool | Input | Visible effect |
|---|---|---|
| `get_outline` | none | none |
| `get_text` | `page` or `slide`, `reveal?` | none, unless `reveal` |
| `get_cells` | `sheet`, `range` (A1), `reveal?` | none, unless `reveal` |
| `search` | `query`, `case_sensitive?` | matches highlight |
| `show_match` | `match` | scrolls to and marks that match |
| `go_to` | `page` or `slide` or `sheet` | scrolls / switches |
| `slideshow` | `action`: `start` / `next` / `previous` / `go_to` / `exit`, `slide?` | the show |

Numbers in inputs and results are 1-based (what people and models say); the controller is 0-based.

Errors come back as results (`{ error: code, message }`) the model can read and recover from, e.g.
`no-such-page`, `not-a-spreadsheet`, `text-unavailable`, `needs-user`, `busy`.

Definitions are written for models: each description says what the tool does, what it costs, and when to
prefer another (e.g. "use `search` before reading pages one by one").

### Part C: limits and protection

- Text results are capped (per call, by characters) and say when they were cut, so one call cannot flood the
  model's context. `search` returns at most N matches plus the total. Exact caps are the builder's call.
- Copy protection: if the viewer's effective `allowCopy` is false (prop or the server's
  `X-OfficeView-Protection: no-copy`), `get_text` and `get_cells` return `text-unavailable` and `search`
  returns locations without snippets. `get_outline` keeps counts, kinds and sheet names but withholds slide
  titles and headings. Navigation and highlighting still work. (My call: the agent is a copy channel, so the
  copy setting governs it.)
- Streamed documents: text reads go through the server's copy op and its policy, caps, rate limits and
  audit; search uses the server's search (positions only). With the server default (`copy: false`) the agent
  can navigate and locate but not read. Phase 1 is client-side only: an agent read is the same `copy` op as a
  person's copy, under the same limits and audit, with no new wire field (my call; a server-visible "agent"
  marker can come later if operators ask for it).

### Part D: slideshow and the click requirement

Browsers allow a show (and full screen) only right after a real click or key press; a tool call arriving
seconds later is not one, so `present()` rejects `gesture-required`. Therefore:

- `slideshow {action:'start'}` with the assistant UI: the assistant shows a "Start slideshow" button (the
  pencil points at it); the tool resolves once the person clicks and the show starts, or returns
  `needs-user` if dismissed or after a timeout.
- Without the assistant UI: the tool returns `needs-user`; the developer can start the show from their own
  button with `present()`.
- Once a show runs, `next` / `previous` / `go_to` / `exit` need no click.

### Part E: the assistant UI

```tsx
<OfficeFile ref={viewer} data={file} />
<OfficeAssistant viewer={viewer} agent={myAgent} />
```

```ts
type Agent = (turn: {
  message: string                 // what the person typed
  history: AssistantMessage[]     // earlier turns, for agents that do not keep their own
  tools: DocumentTools            // same shape as createDocumentTools; calls are shown in the UI
  signal: AbortSignal             // the person pressed Stop
}) => AsyncIterable<string> | Promise<string>  // reply text, streamed or whole
```

`history` (my call) holds the person's and agent's messages plus, per turn, the tool steps taken as
`{ tool, input, result }` with results already capped, in a vendor-neutral shape. An agent without memory
can rebuild context from it; adapters turn it into a provider's message format.

The developer's agent calls `tools.run` itself, in the browser, or relays tool calls from its server and
runs them here. Every `run` through these tools animates the pencil and adds a step line ("Searching for
'Q3 revenue'… 3 matches") to the conversation, so the UI needs no other events.

Layout (my call): a floating pencil in the viewer's bottom-right corner. Clicking it opens a chat popover
anchored to it; the pencil stays visible and animates while the agent works. A `placement` prop allows a
docked side panel instead. The UI uses the viewer's theme tokens (`--ov-color-*`) and `data-ov-theme`, so it
matches light and dark. Keyboard and screen-reader accessible; Stop cancels the turn.

### Part E2: the assistant during a slideshow (owner, 2026-12-13)

A full-screen show displays only the show's surface, so the floating pencil and chat would vanish. Decided:

- During a show the assistant is hidden by default. The person brings it up with a hot key or from a menu;
  the same key or Esc-from-the-input puts it away.
- Summoned, it is a floating pencil with one callout: a single speech bubble holding the agent's latest
  reply or step, and the input. No chat history in the show; the full conversation is still there after.
- The show today has no menu, so phase 1 adds a minimal one: a small control that appears in a corner when
  the pointer moves (as PowerPoint's show toolbar does), with an "Assistant" item. My call.
- Hot key: `A` (my call). It is unused in the show's key table (`src/slideshow/player/keys.ts`, which follows
  PowerPoint's), needs no modifier (Ctrl/Alt/Meta keys are left to the browser), and is easy to say.
- While the callout's input has focus, the show's keys (Space, N, P, digits, B/W, Esc) do not act on the
  show; Esc leaves the input first. Agent steps (`next`, `go_to`, …) still play.
- The pencil and callout render inside the show's host element so full screen includes them, and they never
  appear on the presenter window's audience preview or in a captured slide. They reuse the same pencil and
  states as Part F.

### Part F: the pencil

An original pencil character (not a paperclip; no Microsoft names or art). States:

| State | When |
|---|---|
| idle | nothing happening (subtle, occasional) |
| listening | the person is typing |
| thinking | waiting on the agent's first reply text or between steps |
| working | a tool is running (reading, searching, moving) |
| pointing | a tool just revealed something, or the start-slideshow button is up |
| done | the turn ended normally |
| unsure | a tool error, or the agent failed |

Codex designs the look and animations (as SVG + CSS keyframes, delivered as a design note plus drafts for
review). The owner approves the pencil. That work runs alongside the UI: the UI is built against placeholder
stills with the same state names, and the approved pencil drops in before release (my call). Requirements: reads at 48–96 px; works in light and dark; every state is recognisable as a still
frame (reduced motion shows stills and short cross-fades only); idle motion is rare and small; no sound.

## Testing and evidence

- Controller: unit tests per viewer path (legacy docx, pptx, default xlsx, interactive xlsx, streamed) with
  `showToolbar` both on and off; user-navigation-wins cases.
- Tools: definitions validate as JSON Schema; `run` covers each tool, 1-based mapping, caps, every error
  code, copy-protected and streamed-default refusals.
- Assistant UI and pencil: runtime-verify evidence (screenshots/video of a scripted fake agent driving a
  docx, a pptx including the start-slideshow button, and an xlsx), console clean, reduced-motion stills.
- Eager budget: the main library's eager bundle stays within `scripts/eager-budget.ts`.

## Left to the builder

Exact names of controller methods, caps, error-code list, how page tracking is hoisted, the package's build
and publish setup (follow `packages/omml`), and the assistant's exact markup and styling within the
theme tokens.
