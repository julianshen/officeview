import type { ReactNode } from 'react'
import { Code } from './code'
import { DocShell, H3, Note, Props, Section, Table, c, type DocNav, type PropRow } from './doc-kit'
import { REPO, href, mount } from './layout'
import { ACCENTS, ACCENT_KEYS, COLOR_TOKENS, THEME_DEFAULTS, type ColorToken } from '../../src/styles/tokens'

const NAV: DocNav = [
  ['Getting started', [['introduction', 'Introduction'], ['installation', 'Installation'], ['getting-started', 'Quick start'], ['sizing', 'Sizing the viewer'], ['formats', 'Supported formats']]],
  ['Components', [['officefile', '<OfficeFile>'], ['officedoc', '<OfficeDoc>'], ['props', 'Props reference'], ['viewer-handle', 'OfficeViewerHandle']]],
  ['Loading documents', [['sources', 'Byte sources'], ['progress', 'Progress'], ['authentication', 'Authenticated downloads'], ['load-office-file', 'loadOfficeFile()'], ['use-office-file', 'useOfficeFile()'], ['streaming', 'Server streaming']]],
  ['Features', [['theming', 'Theming'], ['search', 'Search and selection'], ['protection', 'Copy and print'], ['watermarks', 'Watermarks'], ['server-headers', 'Server headers'], ['slideshow', 'Slideshow'], ['spreadsheets', 'Interactive spreadsheets'], ['pivots', 'Tables and pivots'], ['conditional-formatting', 'Conditional formatting'], ['charts', 'Charts'], ['equations', 'Equations'], ['fonts', 'Fonts'], ['shaping', 'Text shaping']]],
  ['AI assistant', [['controller', 'Viewer controller'], ['document-tools', 'Document tools'], ['assistant-ui', 'Assistant UI'], ['assistant-slideshow', 'In a slideshow']]],
  ['Reference', [['low-level', 'Low-level API'], ['types', 'Types'], ['limitations', 'Known limitations']]],
]

// ---------------------------------------------------------------------------
// Content
// ---------------------------------------------------------------------------

const VIEW_PROPS: PropRow[] = [
  ['locale', 'string', "'en-US'", <>The language of the viewer's own text: {c('en-US')}, {c('en-GB')}, {c('zh-CN')}, {c('zh-TW')}, {c('zh-HK')}, {c('ja')}, {c('ko')}, {c('de')} or {c('es')}, or a tag near one of them. The document itself is not translated. The translations are drafts that no native speaker has reviewed.</>],
  ['messages', 'Partial<ViewerMessages>', '', <>Your own text for some messages, by id. Keep the object the same between renders with {c('useMemo')}.</>],
  ['theme', "'light' | 'dark' | 'system'", "'system'", <>Colour theme of the viewer chrome. {c("'system'")} follows {c('prefers-color-scheme')}. The document itself is never themed. See <a href="#theming">Theming</a>.</>],
  ['accent', "'red' | 'blue' | 'silver' | 'forest' | 'amber' | 'violet' | 'teal' | 'custom'", "'red'", <>Accent colour set for primary actions, selection, Find and focus rings. See <a href="#theming">Theming</a>.</>],
  ['customAccent', 'string', '', <>The accent for {c('accent="custom"')}, as {c('#RRGGBB')}. Its hover, signal and pale tiers are derived.</>],
  ['showAppearance', 'boolean', 'true', <>The identity bar's Appearance button: the reader picks a mode and an accent, kept in {c('localStorage')} ({c('officeview:appearance')}). A part set with {c('theme')} or {c('accent')} is fixed and not offered.</>],
  ['title', 'string', '', <>File name shown in the identity bar, with its extension as a tag. {c('<OfficeFile>')} derives one from a {c('File')}, the URL or {c('Content-Disposition')}.</>],
  ['showToolbar', 'boolean', 'true', 'Show the page viewer\'s chrome (Word, PowerPoint, RTF, ODT and page-mode Excel): the identity bar above the pages and the dock band below them. On the spreadsheet viewer it hides the identity bar.'],
  ['showZoomControls', 'boolean', 'true', 'Show the zoom controls.'],
  ['showSearch', 'boolean', 'true', <>Show Find. {c('Ctrl/⌘+F')} opens it while the viewer has focus.</>],
  ['pageGapPx', 'number', '', 'Gap between pages, in CSS pixels.'],
  ['background', 'string', '', <>Backdrop colour around the pages. Overrides the {c('--ov-color-backdrop')} token.</>],
  ['className', 'string', '', 'Class name of the scrolling page region.'],
  ['style', 'CSSProperties', '', 'Inline style of the scrolling page region.'],
  ['allowCopy', 'boolean', 'true', <>{c('false')} removes text selection, the Copy button and the copy shortcut. See <a href="#protection">Copy and print</a>.</>],
  ['allowPrint', 'boolean', 'true', <>{c('false')} hides the Print button and removes the viewer from the browser's print output.</>],
  ['watermark', 'WatermarkOptions', '', <>Text painted into every page. See <a href="#watermarks">Watermarks</a>.</>],
  ['fallbackFonts', 'FallbackFontsOptions', '', <>Pin explicit font fallback chains. See <a href="#fonts">Fonts</a>.</>],
  ['shaping', 'ShapingOptions', '', <>Shape text with HarfBuzz in fonts you supply. See <a href="#shaping">Text shaping</a>.</>],
  ['officeMath', 'boolean', 'true', <>Draw equations as math. {c('false')} shows a Word equation as linear text and a PowerPoint or Excel equation as the picture Office saved. See <a href="#equations">Equations</a>.</>],
  ['interactiveSheets', 'boolean', 'false', <>Open Excel files in the interactive grid viewer (experimental). See <a href="#spreadsheets">Interactive spreadsheets</a>.</>],
  ['allowPresent', 'boolean', 'true', <>Allow presenting PowerPoint decks. {c('false')} hides Present and makes {c('present()')} reject.</>],
  ['presentShortcuts', 'boolean', 'true', <>{c('F5')} / {c('Shift+F5')} start a show while focus is inside the viewer.</>],
  ['slideShowMotion', "'auto' | 'full' | 'reduced'", "'auto'", <>{c("'auto'")} follows {c('prefers-reduced-motion')}; {c("'reduced'")} turns transitions into short crossfades.</>],
  ['onSlideShowStart', '() => void', '', 'A show has started.'],
  ['onSlideShowEnd', '() => void', '', <>Fires exactly once per started show, before {c('session.ended')} resolves.</>],
  ['onSlideShowSlideChange', '(slideIndex: number, buildIndex: number) => void', '', 'The slide or the click checkpoint changed.'],
  ['onSlideShowDiagnostic', '(d: SlideShowDiagnostic) => void', '', 'An effect was approximated, replaced or refused. Deduplicated per effect and slide.'],
]

/** What each colour token is used for. The light and dark values come from the library's own defaults. */
const TOKEN_USE: Record<ColorToken, string> = {
  'surface': 'Menus, dialogs, popovers, the phone sheets',
  'chrome': 'Identity bar, sheet toolbar and status line',
  'field': 'Text inputs and selects',
  'border': 'Panel, toolbar, divider and outline-button borders',
  'input': 'Borders of text inputs and selects',
  'text': 'Primary chrome text',
  'muted': 'Secondary text (status line, hints)',
  'icon': 'Toolbar and header icons',
  'hover': 'Hover and pressed background',
  'accent': 'Active and selected controls, primary buttons',
  'on-accent': 'Text and icons on accent',
  'header': 'Spreadsheet header background',
  'header-text': 'Spreadsheet header labels',
  'header-active': 'No longer read (kept for compatibility)',
  'gridline': 'Dividers between spreadsheet header cells',
  'ring': 'Keyboard focus outline',
  'destructive': 'Destructive buttons',
  'on-destructive': 'Text on destructive',
  'scrim': 'Backdrop behind dialogs and phone sheets',
  'error': 'Error text',
  'dock': 'The command dock under the pages',
  'on-dock': 'Text, icons and the focus ring on the dock',
  'dock-hover': 'Hovered and pressed dock controls',
  'backdrop': 'Area around the pages or sheet',
  'selection': 'Cell selection border (on paper)',
  'selection-fill': 'Cell selection fill (on paper)',
  'find': 'Find match highlight (on paper)',
  'find-active': 'Active match outline (on paper)',
  'text-selection': 'Text selection (on paper)',
  'pending': 'Tile “Loading…” placeholder (on paper)',
  'pending-text': 'Placeholder text, on pending',
  'freeze': 'Frozen-pane divider (on paper)',
}

const ASSISTANT_README = `${REPO}/blob/main/packages/assistant/README.md`

const CONTROLLER_METHODS: ReactNode[][] = [
  [c('outline()'), c('ViewerOutline'), <>{c('kind')} ({c("'document' | 'slides' | 'sheets'")}), {c('count')}, {c('copyAllowed')}, and where the document has them {c('headings')}, slide {c('titles')}, {c('sheets')} (names) and a deck's {c('hidden')} slides.</>],
  [c('text(target, { reveal? })'), c('{ text }'), <>The text of one page, slide or sheet. Not capped: cap it before you give it to a model.</>],
  [c('cells(sheet, range, { reveal? })'), c('ViewerCells'), <>The displayed text of the visible, non-empty cells of an A1 cell or range, as {c('{ ref, text }')} in row-major order, with {c('truncated')} and {c('unavailable')}.</>],
  [c('search(query, { caseSensitive?, limit? })'), c('ViewerSearchResult'), <>Searches and highlights the matches in the viewer. Returns {c('{ query, total, matches }')}.</>],
  [c('showMatch(index)'), c('{ page }'), 'Makes a match of the last search the active one and brings it into view.'],
  [c('clearSearch()'), c('void'), 'Clears the search and its highlights.'],
  [c('goTo(target)'), c('ViewerPosition'), 'Scrolls to a page, slide or sheet.'],
  [c('where()'), c('ViewerPosition'), <>The current position: {c('kind')}, {c('page')}, {c('count')}, {c('presenting')} and, on a sheet, {c('sheet')} and {c('cell')}. Synchronous.</>],
  [c('slideshow()'), c('ViewerShow | null'), 'The running slideshow of this viewer, or null.'],
  [c('presentFrom?(page)'), c('number | ViewerError'), <>The {c('from')} that {c('present()')} takes to open the show on a deck's page. Optional.</>],
  [c('on(listener)'), 'unsubscribe function', 'Subscribes to viewer events.'],
]

const CONTROLLER_ERRORS: ReactNode[][] = [
  [c('no-such-page'), 'The page or slide does not exist (or, for a show, is hidden or outside its range).'],
  [c('no-such-match'), 'No such match in the last search, or there was no search.'],
  [c('search-changed'), 'The person changed the search since the match list was made. Search again.'],
  [c('text-unavailable'), 'The document does not allow copying text, or a streamed policy withholds it.'],
  [c('not-supported'), 'This viewer cannot do that.'],
  [c('document-changed'), 'The viewer opened another document, or went away, or a stream session ended.'],
  [c('empty-query'), 'The search query is empty.'],
  [c('not-moved'), 'The view could not bring the target into sight.'],
  [c('not-ready'), 'The viewer is still loading, or a stream session is resuming. Try again.'],
  [c('not-a-spreadsheet'), <>{c('cells()')} or a sheet target on a document or deck.</>],
  [c('no-such-sheet'), 'No sheet with that name or index.'],
  [c('bad-range'), 'The range is not an A1 cell or range.'],
  [c('too-large'), "A streamed document's text is over the server's copy limit."],
  [c('quota-exhausted'), "A streamed session's copy quota is used up."],
  [c('rate-limited'), 'The server is limiting text requests. Wait and retry.'],
  [c('bad-query'), "The query is over a streamed document's limit (256 characters)."],
  [c('sorted-view'), 'A streamed sheet is sorted in the view, so a range is not one block of it. Clear the sort first.'],
]

const CONTROLLER_PATHS: ReactNode[][] = [
  ['Word, ODT, RTF and PowerPoint', <>One page or slide per number. {c('text()')} reads one page. {c('search()')} returns snippets. {c('outline()')} gives {c('headings')} for documents and slide {c('titles')} and {c('hidden')} for decks.</>],
  ['Spreadsheets (paged and interactive)', <>One page per sheet; a {c('{ sheet }')} target is a name or a 0-based index. {c('cells()')} reads up to 5000 cells; past that {c('truncated')} is set. {c('unavailable')} lists formula cells whose value cannot be shown, and they count toward the 5000. {c('search()')} matches name their {c('sheet')} and, on an interactive sheet, their {c('cell')}. On an interactive sheet {c('text()')} answers {c('not-supported')}: use {c('cells()')}. On an interactive sheet {c('search()')} with {c('caseSensitive: true')} answers {c('not-supported')}.</>],
  ['Streamed documents (units mode)', <>Word, PowerPoint, and Excel with {c("streamSheets: 'units'")}. Pages are the server's units, hidden slides included. {c('search()')} returns positions only, no snippets, and the outline has no titles or headings. A units-mode workbook has print pages, not sheets: {c('cells()')} and {c('{ sheet }')} targets answer {c('not-supported')}.</>],
  ['Streamed workbooks (tiles mode)', <>{c('cells()')} reads the server's displayed text. The range is clipped to the used extent and then to whole rows while visible rows times columns stay within 5000; {c('truncated')} says when something was left out, and there is no {c('unavailable')}. {c('search()')} returns {c('sheet')} and {c('cell')} with no snippet. A session without sheet text answers {c('not-supported')} for both. {c('text()')} answers {c('not-supported')} (read sheets with {c('cells()')}), and {c('search()')} with {c('caseSensitive: true')} answers {c('not-supported')}.</>],
]

const TOOL_ROWS: ReactNode[][] = [
  [c('get_outline'), c('{}'), <>{c('kind')}, {c('count')}, {c('copy_allowed')}, {c('headings')}, {c('titles')}, {c('sheets')}, {c('hidden')} (a deck's hidden slides), {c('truncated')}</>, 'Reads text.'],
  [c('get_text'), <>exactly one of {c('page')} or {c('slide')}; {c('offset?')}, {c('reveal?')}</>, <>{c('text')}, {c('truncated')}, {c('next_offset?')}, {c('total_chars?')}</>, <>Reads text. Moves the view only with {c('reveal: true')}.</>],
  [c('get_cells'), <>exactly one of {c('sheet')} or {c('sheet_number')}; {c('range')} (for example {c('A1:D20')}); {c('reveal?')}</>, <>{c('sheet')}, {c('range')}, {c('cells')} ({c('{ ref, text }')}), {c('unavailable?')}, {c('truncated')}</>, <>Reads text. Moves the view only with {c('reveal: true')}.</>],
  [c('search'), <>{c('query')}, {c('case_sensitive?')}</>, <>{c('total')}, {c('truncated')}, {c('matches')} (each with {c('match')}, its place and {c('snippet?')})</>, 'Reads text and moves the view: matches are highlighted.'],
  [c('show_match'), c('match'), 'The match and its place.', 'Moves the view.'],
  [c('go_to'), <>exactly one of {c('page')}, {c('slide')}, {c('sheet')} or {c('sheet_number')}</>, <>The new position and {c('presenting')}. During a show it moves the view behind the show.</>, 'Moves the view.'],
  [c('slideshow'), <>{c('action')}: {c('start')}, {c('next')}, {c('previous')}, {c('go_to')} (needs {c('slide')}) or {c('exit')}; {c('slide?')}</>, <>{c('{ slide, presenting: true }')}, or {c('{ presenting: false }')} when the show ended.</>, 'Moves the view.'],
]

const LIMIT_ROWS: ReactNode[][] = [
  [c('textChars'), '8000', <>Characters per {c('get_text')} call. Continue with {c('offset: next_offset')}.</>],
  [c('searchMatches'), '20', <>Matches per {c('search')} call. {c('total')} still counts all.</>],
  [c('snippetChars'), '160', 'Characters per search snippet, and per heading or slide title in the outline.'],
  [c('cells'), '500', <>Cells per {c('get_cells')} call.</>],
  [c('outlineItems'), '200', 'Headings, slide titles, sheet names and hidden slides in the outline, each list on its own.'],
  [c('slideshowStartMs'), '120000', <>How long {c('slideshow')} {c('start')} waits for the person.</>],
]

const TOOL_ERRORS: ReactNode[][] = [
  [c('unknown-tool'), 'No tool has that name.'],
  [c('bad-input'), 'The input does not match the schema. The message names the field.'],
  [c('no-viewer'), 'The ref is empty: no viewer is mounted.'],
  [c('viewer-error'), 'The viewer failed in a way that has no code. The message is the failure\'s own.'],
  [c('busy'), 'Eight calls that move the view are already waiting.'],
  [c('disposed'), <>{c('dispose()')} was called on this tools object. Make a new one.</>],
  [c('needs-user'), <>{c('slideshow')} {c('start')} needs the person: there is no hook, the person dismissed it, the hook did not settle in time or rejected with {c('gesture-required')} or {c('cancelled')}, or no show appeared after it resolved.</>],
  [c('not-a-presentation'), <>{c('slideshow')} on a document or sheet.</>],
  [c('not-presenting'), <>{c('next')}, {c('previous')}, {c('go_to')} or {c('exit')} with no show running.</>],
]

const ASSISTANT_PROPS: PropRow[] = [
  ['viewer', '{ current: OfficeViewerHandle | null }', '', 'The viewer\'s ref. Required. A different ref object starts a new conversation.'],
  ['agent', 'Agent', '', 'Your model call. Required.'],
  ['placement', "'floating' | 'docked'", "'floating'", 'A pencil button and popover, or a docked panel.'],
  ['theme', "'light' | 'dark' | 'system'", '', <>The assistant's theme. Default: the nearest {c('data-ov-theme')}, else {c("'system'")}.</>],
  ['locale', 'string', '', <>The language of the assistant's own text, such as {c("'de'")}. Default: the language of the viewer it is in or beside.</>],
  ['messages', 'Partial<AssistantMessages>', '', <>Your own text for some messages, by id. Keep the object the same between renders with {c('useMemo')}.</>],
  ['title', 'string', "'Assistant'", <>The heading of the popover or panel. The input is labelled “Message to {'{title}'}”.</>],
  ['placeholder', 'string', "'Ask about this document'", "The input's placeholder."],
  ['limits', 'Partial<DocumentToolsLimits>', '', <>Passed to the tools (see <a href="#document-tools">Document tools</a>). Compared by value. A changed value starts a new conversation.</>],
  ['onError', '(error: unknown) => void', '', 'Gets what the agent threw. It is never shown.'],
  ['open', 'boolean', '', <>The popover's open state, when you control it. With {c('onOpenChange')}. Ignored when docked.</>],
  ['onOpenChange', '(open: boolean) => void', '', 'Called when the popover opens or closes.'],
  ['className', 'string', '', "Added to the assistant's root."],
]

const PENCIL_STATES: ReactNode[][] = [
  [c('idle'), 'Nothing is happening.', 'Assistant'],
  [c('listening'), 'The input has focus and text.', 'Assistant is listening'],
  [c('thinking'), 'A turn is running and no tool call is.', 'Assistant is thinking'],
  [c('working'), 'A tool call is running.', 'Assistant is working'],
  [c('pointing'), <>A step that moved the view just finished (1.5 s), or “Start slideshow” is up.</>, 'Assistant is pointing at something'],
  [c('done'), 'A turn ended and its last step did not fail (2 s, then idle).', 'Assistant is done'],
  [c('unsure'), 'A step returned an error, or a turn failed (3 s, then idle).', 'Assistant is unsure'],
]

const PENCIL_TOKENS: ReactNode[][] = [
  [c('--ov-assistant-body'), <>{c('#f4c84a')} light, {c('#e8b931')} dark</>, 'The barrel.'],
  [c('--ov-assistant-ink'), c('#45392e'), 'The outlines and the face, drawn on the barrel.'],
  [c('--ov-assistant-glove'), c('#ffffff'), "The hands, the eye glints and the unsure bubble's fill."],
  [c('--ov-assistant-limb'), <>{c('#45392e')} light, {c('#e4e4e7')} dark</>, "The arms, drawn on the host's surface."],
  [c('--ov-assistant-accent'), <>{c('--ov-color-ring')} (the viewer's accent; its lighter signal tier in dark), else {c('#d75353')}</>, 'The rays, strokes, dots, star and bubble outline.'],
  [<>{c('--ov-assistant-tip')}, {c('-wood')}, {c('-eraser')}, {c('-metal')}</>, <>{c('#39332e')}, {c('#e8a95e')}, {c('#e88991')}, {c('#b9c0c5')}</>, 'The graphite, the wood, the eraser and the ferrule.'],
]

function Swatch({ value }: { value: string }) {
  return <span className="swatch"><span style={{ background: value }} /><code>{value}</code></span>
}

function Content() {
  return (
    <>
      <Section id="introduction" title="Introduction">
        <p className="doc-lead">
          officeview is a set of React components that render Office documents on an HTML {c('<canvas>')}. It parses
          the file in the browser, lays it out the way Office does, and paints each page. Nothing is uploaded and no
          HTML conversion takes place, so pages keep their geometry, pagination and fonts. If the file must not reach the
          browser at all, your server can render it and stream the result instead (see <a href="#streaming">Server streaming</a>).
        </p>
        <p>
          Most applications need one component, {c('<OfficeFile>')}, which loads a file from almost any source and shows
          it with a toolbar, zoom, find, selection, printing and, for PowerPoint, a full-screen slideshow. Lower-level
          functions are exported for hosts that want to parse or paint documents themselves.
        </p>
        <p>
          A <a href="#controller">controller</a> lets your code read and drive the open document, and an optional{' '}
          <a href="#assistant-ui">AI assistant</a> package puts a chat next to the viewer, using your own model.
        </p>
        <div className="doc-cards">
          <a href={href('guides/')}><strong>Guides</strong><span>Vite, Next.js, workers, serving files, CSP</span></a>
          <a href={href('examples/')}><strong>Examples</strong><span>Runnable recipes with their source</span></a>
          <a href={href('playground/')}><strong>Playground</strong><span>Open your own file, try every option</span></a>
        </div>
      </Section>

      <Section id="installation" title="Installation">
        <Code lang="bash">{`npm install officeview
# or
pnpm add officeview
yarn add officeview
bun add officeview`}</Code>
        <p>
          React 18 or later is a peer dependency. The package is ESM-only and ships TypeScript declarations. The
          toolbar uses {c('lucide-react')} and {c('motion')} (pinned to {c('15.0.3')}), both loaded in lazy chunks.
        </p>
        <Table
          head={['Import', 'What it is']}
          rows={[
            [c("'officeview'"), 'The components, the loaders and the low-level parse and paint API.'],
            [c("'officeview/style.css'"), 'The viewer stylesheet. Required.'],
            [c("'officeview/worker'"), <>The viewer worker for large spreadsheets. See <a href="#spreadsheets">Interactive spreadsheets</a>.</>],
            [c("'@officeview/assistant'"), <>Separate package ({c('npm install @officeview/assistant')}): tools for a language model, and {c("'@officeview/assistant/ui'")}, a React assistant. See <a href="#document-tools">Document tools</a>.</>],
            [c("'officeview/core'"), <>A React-free entry for <a href="#streaming">server streaming</a>: {c('isStreamSource')}, {c('StreamSourceMisuseError')}, the {c('StreamSource')} type and {c('loadStreamRuntime()')}, which loads the stream client on demand.</>],
          ]}
        />
      </Section>

      <Section id="getting-started" title="Quick start">
        <p>Import the component and, once per application, its stylesheet:</p>
        <Code title="App.tsx">{`import { useState } from 'react'
import { OfficeFile } from 'officeview'
import 'officeview/style.css'

export function App() {
  const [file, setFile] = useState<File | null>(null)
  return (
    <div style={{ height: '100vh', display: 'flex', flexDirection: 'column' }}>
      <input type="file" accept=".docx,.xlsx,.pptx,.odt,.rtf" onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
      <OfficeFile data={file} />
    </div>
  )
}`}</Code>
        <Note>
          <p>
            <strong>The stylesheet is required.</strong> Without {c('officeview/style.css')} the viewer chrome is unstyled and
            the console shows {c('[officeview] style.css not loaded')}. The stylesheet has no reset and every rule is scoped
            to the viewer, so it never restyles your page.
          </p>
        </Note>
        <p>To load a file from a URL, pass a descriptor. The download streams, and the viewer shows progress. In a component that re-renders, create the descriptor once (see <a href="#sources">Byte sources</a>):</p>
        <Code>{`<OfficeFile data={{ url: '/files/report.docx' }} />`}</Code>
      </Section>

      <Section id="sizing" title="Sizing the viewer">
        <p>
          The viewer scrolls its own container: page tracking (“3 / 12”) and Previous / Next move that container, never
          the host page. Give it a constrained height, for example as a flex item in a sized column:
        </p>
        <Code lang="css">{`.viewer-host {
  height: 100vh;            /* or any fixed height */
  display: flex;
  flex-direction: column;
}
.viewer-host > [data-ov-theme-root] {
  flex: 1 1 auto;
  min-height: 0;
}`}</Code>
        <p>
          In a host that lets the viewer grow to its full content height, the container never scrolls, so the page
          readout stays on the first page. The interactive spreadsheet viewer defaults to 400 px tall in an unsized host.
        </p>
      </Section>

      <Section id="formats" title="Supported formats">
        <p>The format is detected from the file's bytes, not its name. All five go through the same component.</p>
        <Table
          head={['Format', 'Rendered']}
          rows={[
            [<span className="fmt fmt-docx">DOCX</span>, 'Paragraph and character styles, lists, tables (spans, merges, repeating headers, shading, borders), inline and floating images, headers and footers with PAGE/NUMPAGES fields, sections, charts, equations.'],
            [<span className="fmt fmt-xlsx">XLSX</span>, 'Sheets, shared strings, number formats, fonts, fills, borders, merged cells, column widths and row heights, formulas (built-in engine), images, charts, sparklines, table and pivot table styles, slicers, timelines, conditional formatting, equations. Optional interactive grid viewer, in which pivot tables can be changed.'],
            [<span className="fmt fmt-pptx">PPTX</span>, 'Shapes, text bodies, pictures with cropping, tables with table styles, master and layout backgrounds and artwork, charts, equations. Full-screen slideshow with transitions, animations and media.'],
            [<span className="fmt fmt-odt">ODT</span>, 'Paragraph and text styles, headings and outline numbering, lists, tables, images, page layouts, headers and footers, page fields. Laid out by the Word engine.'],
            [<span className="fmt fmt-rtf">RTF</span>, 'Runs, font and colour tables, alignment, spacing, sections, Unicode and code-page escapes, tables, PNG and JPEG pictures, list paragraphs.'],
          ]}
        />
      </Section>

      <Section id="officefile" title="<OfficeFile>" lead="Loads a document from a byte source and renders it. This is the component most applications use.">
        <Code>{`import { OfficeFile } from 'officeview'

<OfficeFile
  data={source}                       // see Byte sources and Server streaming
  loading={({ loaded, total }) => <Progress loaded={loaded} total={total} />}
  error={(message) => <p role="alert">{message}</p>}
  theme="system"
/>`}</Code>
        <p>
          {c('<OfficeFile>')} accepts every <a href="#props">viewer prop</a> plus the ones below. It forwards a{' '}
          <a href="#viewer-handle">ref</a> to the viewer.
        </p>
        <Props rows={[
          ['data', 'ByteSource | StreamSource | Promise<…> | null | undefined', '', <>The file, or a stream session. See <a href="#sources">Byte sources</a> and <a href="#streaming">Server streaming</a>. Changing it loads the new file. While it is {c('null')}, the loading state is shown.</>],
          ['loading', 'ReactElement | ((p: Progress) => ReactElement) | null', '', 'Shown while loading. The function form receives live download progress.'],
          ['error', '(message: string) => ReactElement', '', <>Shown when the file cannot be read. Use {c('useOfficeFile')} for structured error codes.</>],
          ['viewerWorker', '() => Worker', '', <>Factory for the module worker that opens large spreadsheets with {c('interactiveSheets')}. See <a href="#spreadsheets">Interactive spreadsheets</a>.</>],
          ['streamClient', '(source: StreamSource) => StreamClient', '', <>Opens a stream session's socket: a WebSocket, or any object with its {c('send')}, {c('close')}, {c('readyState')}, {c('binaryType')} and event listener members. Default {c('new WebSocket(source.url)')}. See <a href="#streaming">Server streaming</a>.</>],
          ['streamFonts', '{ baseUrl: string }', '', 'Where you serve the stream server\'s font pack, for sessions that send drawing commands.'],
          ['onStreamNotice', '(notice: { code: string; unit?: number }) => void', '', 'Notices of a stream session: load notices, page failures, resumes, and the code a session ended with.'],
          ['streamSheets', "'tiles' | 'units'", '', 'How a streamed workbook is shown. Unset: tiles with selection, find and copy where the server supports them.'],
          ['streamImages', "'png'", '', 'The format of streamed page images and sheet tiles. Unset: lossless WebP where the server and the browser support it, PNG otherwise.'],
        ]} />
      </Section>

      <Section id="officedoc" title="<OfficeDoc>" lead="Renders a document that has already been parsed. Use it when you load files yourself.">
        <Code>{`import { OfficeDoc, loadOfficeFile } from 'officeview'

const doc = await loadOfficeFile(bytes)

<OfficeDoc document={doc} theme="dark" />`}</Code>
        <Props rows={[
          ['document', 'OfficeDocSource', '', <>A parsed document, from {c('loadOfficeFile')} or a {c('parse*')} function, or a streamed document from {c('useOfficeFile')} ({c('OfficeDocSource')} is {c('DocxDocument | XlsxDocument | PptxDocument')} or a stream document). ODT and RTF parse to {c('DocxDocument')}.</>],
        ]} />
        <p>
          {c('<OfficeDoc>')} accepts every <a href="#props">viewer prop</a>. It has no {c('viewerWorker')}: large
          spreadsheets should be parsed from bytes through {c('<OfficeFile>')} or {c('useOfficeFile')}.
        </p>
      </Section>

      <Section id="props" title="Props reference" lead="Shared by <OfficeFile> and <OfficeDoc>. All are optional.">
        <Props rows={VIEW_PROPS} />
      </Section>

      <Section id="viewer-handle" title="OfficeViewerHandle" lead="Both components forward a ref with two methods: present() starts a slideshow from your own UI, and controller() reads and drives the document.">
        <Code>{`import { useRef } from 'react'
import { OfficeFile, SlideShowError, type OfficeViewerHandle } from 'officeview'

const viewer = useRef<OfficeViewerHandle>(null)

<button onClick={() => {
  // Call present() synchronously in the click handler: no await before it.
  viewer.current?.present({ from: 'beginning' })
    .then((session) => session.ended)
    .catch((e) => { if (e instanceof SlideShowError) console.warn(e.code) })
}}>Present</button>
<OfficeFile ref={viewer} data={deck} />`}</Code>
        <p>See <a href="#slideshow">Slideshow</a> for {c('present()')} options, the session object and error codes.</p>
        <Code>{`const controller = await viewer.current!.controller()
const outline = await controller.outline()
if (!('error' in outline)) console.log(outline.kind, outline.count)`}</Code>
        <p>
          {c('controller()')} resolves to a {c('ViewerController')}, which reads the outline, text and cells, searches, moves
          the view and drives a running show. See <a href="#controller">Viewer controller</a>.
        </p>
      </Section>

      <Section id="sources" title="Byte sources" lead="data accepts anything byte-shaped, so you can hand the viewer a download instead of waiting for it.">
        <Code>{`<OfficeFile data={bytes} />                         // ArrayBuffer | Uint8Array
<OfficeFile data={file} />                          // Blob or File
<OfficeFile data={fetch('/deck.pptx')} />           // a Response, or a promise of one
<OfficeFile data={response.body!} />                // ReadableStream<Uint8Array>
<OfficeFile data={{ url: '/report.docx' }} />       // a URL descriptor
<OfficeFile data={new Request('/report.docx')} />   // a Request`}</Code>
        <Table
          head={['Source', 'Notes']}
          rows={[
            [c('ArrayBuffer | Uint8Array'), 'Bytes already in memory.'],
            [c('Blob'), <>Including {c('File')}. Its size gives a progress total.</>],
            [c('Response'), <>Non-2xx statuses fail fast with {c('HTTP <status> while downloading the document')}.</>],
            [c('ReadableStream<Uint8Array>'), <>Progress reports {c('loaded')} with no {c('total')}.</>],
            [c('{ url, headers?, credentials? }'), <>Downloaded with {c('fetch')}, streaming progress, optional headers and credentials.</>],
            [c('Request'), 'Carries method, mode and cache settings with it.'],
            [c('Promise<any of these>'), <>For example {c('fetch(url)')} itself.</>],
          ]}
        />
        <Note warn>
          <p>
            <strong>Keep the source object stable.</strong> {c('data')} is compared by identity: a new object loads the file
            again. An inline {c("data={{ url }}")} in a component that re-renders re-downloads the document each time. Create
            the descriptor once, with {c('useMemo')} or outside the component:
          </p>
          <Code>{`const source = useMemo(() => ({ url, headers: { Authorization: \`Bearer \${token}\` } }), [url, token])

<OfficeFile data={source} />`}</Code>
        </Note>
        <Note>
          <p>
            With a byte source, rendering starts once the last byte has arrived: DOCX, XLSX and PPTX are zip files whose
            index sits at the end. Streaming the download makes it visible, not the first page faster. With{' '}
            <a href="#streaming">server streaming</a>, pages are painted as the server sends them.
          </p>
        </Note>
        <p>
          Bytes, Blobs and URL descriptors can be read again, so changing {c('interactiveSheets')} or{' '}
          {c('viewerWorker')} reopens them. A {c('Response')}, stream, {c('Request')} or promise is consumed by its first
          load; pass a fresh one to reload.
        </p>
      </Section>

      <Section id="progress" title="Progress">
        <p>Pass a function as {c('loading')} to receive {c('{ loaded, total }')} as bytes arrive:</p>
        <Code>{`<OfficeFile
  data={{ url: '/files/large.xlsx' }}
  loading={({ loaded, total }) =>
    total ? <Progress value={loaded / total} /> : <Spinner label={\`\${loaded} bytes\`} />
  }
/>`}</Code>
        <p>{c('total')} is present when the source declares a size: a {c('Blob')}, or a response with {c('Content-Length')}.</p>
      </Section>

      <Section id="authentication" title="Authenticated downloads">
        <Code>{`<OfficeFile data={{ url: '/api/files/42', headers: { Authorization: \`Bearer \${token}\` } }} />

// cookies on a cross-site request
<OfficeFile data={{ url: 'https://files.example.com/report.docx', credentials: 'include' }} />

// or do the fetch yourself
<OfficeFile data={fetch(url, { headers: { Authorization: \`Bearer \${token}\` } })} />`}</Code>
        <p>Request headers are never copied into error messages.</p>
      </Section>

      <Section id="load-office-file" title="loadOfficeFile()" lead="Load and parse a file without rendering it.">
        <Code lang="ts">{`function loadOfficeFile(
  source: ByteSource,
  options?: {
    onProgress?: (p: Progress) => void
    onProtection?: (policy: ProtectionPolicy) => void
    onWatermark?: (mark: WatermarkOptions | undefined) => void
  },
): Promise<DocxDocument | XlsxDocument | PptxDocument>`}</Code>
        <Code lang="ts">{`import { loadOfficeFile } from 'officeview'

const doc = await loadOfficeFile(fetch('/report.docx'), {
  onProgress: ({ loaded, total }) => console.log(loaded, total),
})`}</Code>
        <p>
          The format is detected from the bytes. A spreadsheet that exceeds the in-memory limits rejects with a typed
          refusal; use {c('<OfficeFile>')} with a worker for those.
        </p>
      </Section>

      <Section id="use-office-file" title="useOfficeFile()" lead="The hook behind <OfficeFile>, for hosts that render their own loading and error states.">
        <Code>{`import { useMemo } from 'react'
import { OfficeDoc, useOfficeFile } from 'officeview'

function Viewer({ url }: { url: string }) {
  const source = useMemo(() => ({ url }), [url])   // a stable source: see Byte sources
  const state = useOfficeFile(source)
  if (state.status === 'loading') return <Spinner />
  if (state.status === 'error') return <ErrorPanel message={state.message} code={state.code} />
  return (
    <>
      {state.notices?.map((n) => <Banner key={n}>{n}</Banner>)}
      <OfficeDoc document={state.document} />
    </>
  )
}`}</Code>
        <Table
          head={['status', 'Fields']}
          rows={[
            [c("'loading'"), '—'],
            [c("'ready'"), <>{c('document')}, and {c('notices')}: messages such as “Showing saved values”, which you should display.</>],
            [c("'error'"), <>{c('message')}, and for refused spreadsheets {c('code')} and {c('reason')}.</>],
          ]}
        />
        <p>
          Options: {c('onProgress')}, {c('onProtection')}, {c('onWatermark')}, {c('onHeaders')} (the response headers of
          the download), {c('interactiveSheets')}, {c('viewerWorker')}, and the stream options of{' '}
          <a href="#streaming">Server streaming</a>. For a stream source, {c('document')} is a remote document that{' '}
          {c('<OfficeDoc>')} renders, and an error {c('code')} can be a stream error code.
        </p>
      </Section>

      <Section id="streaming" title="Server streaming" lead="Your server renders the file and streams the result. The file never reaches the browser.">
        <Code>{`import { OfficeFile, type StreamSource } from 'officeview'

const source: StreamSource = { kind: 'stream', url: 'wss://viewer.example.com/stream?doc=report', token }

<OfficeFile data={source} onStreamNotice={(n) => console.log(n.code)} />`}</Code>
        <p>
          A {c('StreamSource')} is {c("{ kind: 'stream', url, token? }")}. {c('url')} is your server's WebSocket endpoint;{' '}
          {c('token')} is optional proof for your server's open decision, sent once at the start of the session. You need a
          server that speaks officeview's stream protocol. The reference server is in{' '}
          <a href={`${REPO}/tree/main/server`}>server/</a>; it is not published to npm, and a deployment supplies its own
          authorization and document lookup.
        </p>
        <p>The viewer paints pages, slides or sheet tiles as they arrive. When the server allows it, a reader also gets:</p>
        <ul>
          <li>search, text selection and copy, and a screen-reader text layer, all answered by the server;</li>
          <li>print, and presenting a deck with speaker notes, animations and audio;</li>
          <li>workbooks as tiles with selection, keyboard navigation, resizing, find and copy, and sort and filter on a server that supports them.</li>
        </ul>
        <p>
          There is no zoom in a streamed document, and the {c('watermark')} prop is ignored: the server paints the mark. A
          dropped connection resumes within the server's grace period (30 seconds in the reference server); a session that ends shows its code and calls{' '}
          {c('onStreamNotice')}. The stream client is a lazy chunk, so pages that only open files never download it.
        </p>
        <p>
          The {c('officeMath')} prop does not reach a streamed document: the server draws it. The reference server draws
          equations as math in pages, sheet tiles and the slideshow when started with {c('OV_OFFICE_MATH=1')} (default{' '}
          {c('0')}, which shows them as linear text or Office's saved picture).
        </p>
        <p>
          A {c('StreamSource')} never reaches {c('fetch')}: {c('loadOfficeFile')} throws {c('StreamSourceMisuseError')} if
          given one. {c('isStreamSource(value)')} tests for one. Both are exported from {c("'officeview'")} and, without
          React, from {c("'officeview/core'")}.
        </p>
      </Section>

      <Section id="theming" title="Theming">
        <p>
          The viewer has a light and a dark theme and follows the operating system by default. Set {c('theme')} to force one.
          Only the chrome is themed: pages, sheets and charts stay white paper in both themes.
        </p>
        <p>
          Every colour is a CSS custom property named {c('--ov-color-<name>')}, defined with zero specificity on the
          viewer's theme root ({c('[data-ov-theme-root]')}). Any rule that targets the root overrides it, without{' '}
          {c('!important')}:
        </p>
        <Code lang="css">{`.brand [data-ov-theme-root] {
  --ov-color-border: #c8c6c4;
}
.brand [data-ov-theme-root][data-ov-theme="dark"] {
  --ov-color-border: #484644;
}`}</Code>
        <p>
          One accent colours primary actions, selected states, selection and Find on the page, and focus rings. Seven are
          built in ({c('accent')}, default {c("'red'")}); {c('accent="custom"')} takes any {c('#RRGGBB')} as{' '}
          {c('customAccent')}. The accent is four custom properties, and the accent tokens below read them, so a host can
          also brand the viewer by overriding only these:
        </p>
        <Table
          head={['accent', 'Name', '--ov-accent', '--ov-accent-hover', '--ov-accent-signal', '--ov-accent-pale']}
          rows={ACCENT_KEYS.map((key) => [
            c(key), ACCENTS[key].name,
            <Swatch value={ACCENTS[key].accent} />, <Swatch value={ACCENTS[key].hover} />, <Swatch value={ACCENTS[key].signal} />, <Swatch value={ACCENTS[key].pale} />,
          ])}
        />
        <p>
          {c('hover')} is the pressed and hover shade, {c('signal')} the lighter tier used for rings on the dark desk, and{' '}
          {c('pale')} the selected wash in light. A custom accent derives them: hover 12% darker, signal 22% lighter, pale
          90% white. The token table shows the default accent.
        </p>
        <Table
          head={['Token', 'Light', 'Dark', 'Used for']}
          rows={COLOR_TOKENS.map((name) => [
            c(`--ov-color-${name}`),
            <Swatch value={THEME_DEFAULTS.light[name]} />,
            THEME_DEFAULTS.dark[name] === THEME_DEFAULTS.light[name] ? <span className="muted">same</span> : <Swatch value={THEME_DEFAULTS.dark[name]} />,
            TOKEN_USE[name],
          ])}
        />
        <p>
          Setting {c('--ov-color-accent')} alone re-brands primary buttons and pressed states only; the ring, selection
          and Find have their own tokens, and all of them follow {c('--ov-accent')}. The tokens marked “on paper” are drawn
          on the document's white paper in both themes, so keep their strokes at 3:1 or more against white. Slicer and timeline controls also sit on the
          paper and set their own ring colour.
        </p>
        <p>The rest of the look, the same in both themes unless noted:</p>
        <Table
          head={['Token', 'Default', 'Used for']}
          rows={[
            [c('--ov-control-height'), c('32px'), 'Height of buttons, fields and menu rows, and the side of icon buttons'],
            [c('--ov-menu-list-height'), c('240px'), 'Height of the filter menu’s scrolling value list'],
            [c('--ov-font-family'), c('Roboto, "Noto Sans TC", system-ui, sans-serif'), 'Chrome font. No web font is loaded: provide the faces or system-ui applies'],
            [c('--ov-text-base'), c('13px'), 'Chrome base text size'],
            [c('--ov-text-sm'), c('12px'), 'Small text'],
            [c('--ov-text-xs'), c('11px'), 'Extra-small text'],
            [c('--ov-font-weight-medium'), c('500'), 'Medium weight'],
            [c('--ov-font-weight-semibold'), c('600'), 'Semibold weight'],
            [c('--ov-radius-control'), c('5px'), 'Buttons and fields'],
            [c('--ov-radius-panel'), c('8px'), 'Menus, dialogs and panels'],
            [c('--ov-radius-item'), c('4px'), 'Menu rows'],
            [c('--ov-radius-sheet'), c('8px'), 'Top corners of the phone bottom sheet'],
          ]}
        />
        <p>
          Shadows: {c('--ov-shadow-rest')} on resting controls and {c('--ov-shadow-popover')} on menus and dialogs, both
          darker in dark mode.
        </p>
        <p>
          On touch screens, controls keep a 44 px minimum target: this accessibility floor is not themeable, and a smaller{' '}
          {c('--ov-control-height')} never shrinks a touch target below it. In both themes the defaults meet WCAG contrast for
          text 4.5:1, and for form-field borders and the focus ring 3:1; panel borders and dividers are decorative and lighter.
          Check your own values against the same rules.
        </p>
        <p>
          Presenter View is always dark and is its own theme root. To re-brand it, set {c('--ov-color-*')} on{' '}
          {c('[data-officeview-presenter-view]')} in a linked or {c('<style>')} stylesheet, which is copied into the presenter
          window.
        </p>
        <Note>
          <p>
            For a {c("theme=\"system\"")} viewer, put dark overrides inside {c('@media (prefers-color-scheme: dark)')} and
            target {c('[data-ov-theme-root][data-ov-theme=system]')}.
          </p>
        </Note>
      </Section>

      <Section id="search" title="Search and selection">
        <p>
          Press {c('Ctrl/⌘+F')} in the viewer, or use the toolbar, to search. {c('Enter')} and {c('Shift+Enter')} step through
          matches; {c('Esc')} clears. Matches are highlighted on the canvas and the active one is scrolled into view.
        </p>
        <p>
          Drag to select text, double-click for a word and triple-click for a line. A selection can span pages. Copy with{' '}
          {c('Ctrl/⌘+C')} or the toolbar's Copy button. Search and selection work the same way in every format.
        </p>
      </Section>

      <Section id="protection" title="Copy and print">
        <Code>{`<OfficeFile data={source} allowCopy={false} allowPrint={false} />`}</Code>
        <ul>
          <li>{c('allowCopy={false}')} removes text selection, the copy shortcut and the Copy button, and blocks native copy and the context menu inside the viewer.</li>
          <li>{c('allowPrint={false}')} hides the Print button, blocks {c('Ctrl/⌘+P')} while the viewer has focus, and removes the viewer from the browser's print output. Other content on the page still prints.</li>
        </ul>
        <p>
          When printing is allowed, Print draws the pages into one PDF, each at its own size, and prints that PDF, so
          your page's content never reaches the printout. An Excel sheet prints as paper pages, with the sheet's own
          paper size, orientation, margins and scale.
        </p>
        <Note warn>
          <p>
            These are deterrents, not DRM. A reader can still take screenshots or use developer tools. If a document is
            confidential, serve it only to authorised users and treat the viewer as a preview.
          </p>
        </Note>
      </Section>

      <Section id="watermarks" title="Watermarks">
        <Code>{`<OfficeFile
  data={source}
  watermark={{ text: 'CONFIDENTIAL', placement: 'tile', rotate: -45, opacity: 0.15 }}
/>`}</Code>
        <Props rows={[
          ['text', 'string', '', 'The mark. Empty text disables the watermark.'],
          ['placement', "'tile' | 'center' | 'header' | 'footer'", "'tile'", 'Where the mark is painted on each page.'],
          ['rotate', 'number', '-45', 'Degrees clockwise.'],
          ['opacity', 'number', '0.15', <>Clamped to {c('0..1')}.</>],
          ['color', 'string', '', 'Any CSS colour. When unset, a colour is chosen from the page background so the mark stays visible.'],
          ['fontSizePt', 'number', '', '7% of the page width when unset.'],
          ['fontFamily', 'string', '', 'Font family of the mark.'],
        ]} />
        <p>
          The mark is painted into the page bitmap underneath the content, so hiding an element does not remove it. It is
          excluded from search.
        </p>
      </Section>

      <Section id="server-headers" title="Server headers" lead="When the viewer downloads the file itself, the server can impose protection and a watermark.">
        <Code lang="http">{`X-OfficeView-Protection: no-copy, no-print
X-OfficeView-Watermark: text=CONFIDENTIAL; placement=tile; rotate=-45; opacity=0.15`}</Code>
        <ul>
          <li>{c('X-OfficeView-Protection')} tokens deny one capability each. The header and the props merge most-restrictively: a server denial cannot be re-enabled from props.</li>
          <li>{c('X-OfficeView-Watermark')} takes {c('key=value')} pairs separated by {c(';')} ({c('text')}, {c('placement')}, {c('rotate')}, {c('opacity')}, {c('color')}, {c('fontSize')}, {c('font')}). Keys are case-insensitive and values are percent-decoded; a {c(';')} inside the text is written {c('%3B')}. The header wins over the {c('watermark')} prop.</li>
          <li>A missing or malformed header changes nothing, so existing servers need no changes.</li>
        </ul>
        <p>
          The policy is sealed from the response that delivered the document and resets when {c('data')} changes. For
          cross-origin downloads, expose the headers with {c('Access-Control-Expose-Headers')}.
        </p>
      </Section>

      <Section id="slideshow" title="Slideshow">
        <p>
          PowerPoint decks can be presented full screen, with their transitions (including 3-D transitions and Morph),
          animations, timings, triggers, audio and video, and with Presenter View. The show engine is a lazy chunk; it
          draws with WebGL2 and falls back to Canvas 2D.
        </p>
        <H3>Starting a show</H3>
        <ul>
          <li>The <strong>Present</strong> button in the toolbar, with “From beginning”, “From current slide” and “Presenter View” in its menu.</li>
          <li>{c('F5')} from the beginning, {c('Shift+F5')} from the current slide, {c('Alt+F5')} with Presenter View, while focus is inside the viewer.</li>
          <li>Your own UI, through the <a href="#viewer-handle">ref</a>.</li>
        </ul>
        <p>A running show can be driven from code with <a href="#controller">{c('controller.slideshow()')}</a>.</p>
        <H3>present(options)</H3>
        <Props rows={[
          ['from', "'beginning' | 'current' | number", "'beginning'", 'Where to start; a number is a 0-based slide index.'],
          ['presenterView', "boolean | 'auto'", "'auto'", <>{c('true')} opens Presenter View in a second window. {c("'auto'")} does so only when a two-screen placement is ready. {c('false')} shows the audience view only.</>],
        ]} />
        <Note>
          <p>
            Browsers only allow full screen during a user gesture. Call {c('present()')} synchronously inside the click
            or key handler. If full screen is refused, the show runs in the window instead.
          </p>
        </Note>
        <H3>SlideShowSession</H3>
        <p>{c('present()')} resolves to a session:</p>
        <Code lang="ts">{`interface SlideShowSession {
  readonly slideIndex: number                    // 0-based
  readonly buildIndex: number                    // click checkpoint within the slide
  readonly surface: 'fullscreen' | 'in-window'
  readonly presenter: 'window' | 'swap' | 'none'
  next(): void
  previous(): void
  goTo(slideIndex: number): void
  exit(): void                                   // idempotent
  readonly ended: Promise<void>                  // resolves once; never rejects
}`}</Code>
        <H3>Errors</H3>
        <p>{c('present()')} rejects with a {c('SlideShowError')} whose {c('code')} is one of:</p>
        <Table
          head={['code', 'When']}
          rows={[
            [c('gesture-required'), 'The browser reports no user activation for the call.'],
            [c('not-presentable'), <>The document is not a PowerPoint deck, or {c('allowPresent')} is false.</>],
            [c('already-presenting'), 'A show is already starting or running on the page.'],
            [c('load-failed'), 'The slideshow chunk or the show data could not be loaded.'],
            [c('cancelled'), 'The start was cancelled: Esc, unmount or a document change.'],
            [c('invalid-slide'), <>{c('from')} is not a slide index in range.</>],
          ]}
        />
        <H3>Keys during a show</H3>
        <Table
          head={['Action', 'Input']}
          rows={[
            ['Next build or slide', 'Click, Space, Enter, →, ↓, Page Down, N, swipe left'],
            ['Previous', '←, ↑, Page Up, P, Backspace, swipe right'],
            ['First / last slide', 'Home / End'],
            ['Go to slide n', 'Type the number, then Enter'],
            ['Black / white screen', 'B or . / W or ,'],
            ['Exit', 'Esc or -'],
          ]}
        />
        <H3>Embedding in an iframe</H3>
        <p>
          Full screen needs {c('allow="fullscreen"')}, Presenter View's window needs {c('allow-popups')} in a sandbox, and
          two-screen placement needs {c('allow="window-management"')}. Without them the show still runs, in the window or
          on one screen, and reports a diagnostic.
        </p>
        <Note>
          <p>
            Every effect that is approximated, replaced or refused is reported through {c('onSlideShowDiagnostic')}. The
            full effect catalogue is in <a href={`${REPO}/blob/main/docs/validation/slideshow.md`}>docs/validation/slideshow.md</a>.
          </p>
        </Note>
      </Section>

      <Section id="spreadsheets" title="Interactive spreadsheets">
        <p>
          {c('interactiveSheets')} opens Excel files in a grid viewer with tiled rendering, frozen panes, 25%–400% zoom,
          selection, sorting, filtering, find and copy. It is experimental and off by default; with it off, spreadsheets render
          as fit-to-width pages and the grid code is never loaded.
        </p>
        <Code>{`// viewer-worker.ts
import 'officeview/worker'`}</Code>
        <Code>{`import { OfficeFile } from 'officeview'

const createViewerWorker = () =>
  new Worker(new URL('./viewer-worker.ts', import.meta.url), { type: 'module' })

<OfficeFile data={file} interactiveSheets viewerWorker={createViewerWorker} />`}</Code>
        <p>
          The worker is optional. Small workbooks open in memory; a workbook admitted as large opens in the worker, which
          keeps its pages and serves the grid bounded windows. Without a worker, large files open in a compatibility mode.
          With Vite, set {c("worker: { format: 'es' }")}.
        </p>
        <ul>
          <li><strong>View-only.</strong> Sorting, filtering, resizing and pivot changes never change the file.</li>
          <li><strong>Formulas.</strong> Small files are recalculated by the built-in engine; large files show their saved values, with a notice.</li>
          <li><strong>Capacity.</strong> The full 1,048,576 × 16,384 grid is addressable; memory budgets differ for desktop and mobile.</li>
        </ul>
        <H3>Cell sparklines</H3>
        <p>
          Excel sparklines are small charts painted inside worksheet cells in both page and interactive grid views. Verified
          types are line, column and win/loss, with marker and point highlighting, negative bar colours, empty and hidden-data
          handling, shared or custom scales, date axes and right-to-left order. A group-scale example appears in the{' '}
          <a href={href('demos/')}>KPI trends demo</a>.
        </p>
        <p>
          External-workbook and defined-name references, missing sheets, malformed or multi-area data ranges, invalid hosts,
          cap overflow and non-conforming custom scales are not drawn; the viewer reports a diagnostic. A date-axis group with no date range draws nothing, as in Excel. Some edge behaviour is
          still unverified against Excel, including line-negative markers, zero-boundary and all-positive-column axes, exact
          date ties, hidden or filter-hidden date endpoints, text layering, and column-oriented or quoted-sheet references. See the{' '}
          <a href={`${REPO}/blob/main/docs/validation/xlsx-sparklines.md`}>sparkline validation record</a> for the verified scope.
        </p>
        <p>The README covers admission limits, filter semantics and accessibility in detail.</p>
      </Section>

      <Section id="pivots" title="Tables and pivots">
        <p>
          Excel tables and pivot tables are drawn in their table styles (the built-in styles and custom ones), and slicers
          and timelines in their styles, in every view, print and export included. A pivot opens as saved. In the
          interactive viewer you can change it, and it is recomputed from the data saved with it:
        </p>
        <ul>
          <li>expand and collapse items with the ± buttons, or Alt+→ / Alt+← on the cell;</li>
          <li>filter (label, value, date, top 10), sort and pick a report-filter item from the field dropdowns, or Alt+↓;</li>
          <li>move fields in the field list (<strong>Pivot fields</strong> in the toolbar), change a value's summary function, "Show Values As" and number format, and group dates and numbers;</li>
          <li>select or clear a slicer item, and pick or clear a timeline range or level;</li>
          <li>go back with <strong>Reset to saved view</strong>.</li>
        </ul>
        <p>
          Cell references into the pivot, {c('GETPIVOTDATA')} formulas and linked charts follow the change. Only pivots the
          viewer can reproduce exactly from their saved data become interactive, and a change Excel was not measured on is
          refused with a message, never guessed. Captions such as &ldquo;Column Labels&rdquo; come from Excel's measured
          Traditional Chinese captions or from the captions the file saved, so a change that needs a caption the file never
          saved (the first column field of an English pivot, for example) is refused. Print shows a changed pivot as saved. Try it in the{' '}
          <a href={href('demos/#pivot')}>pivot demo</a>.
        </p>
        <p>
          Hosts that call {c('renderSheet')} directly must first {c('await preloadTableStyles()')}; {c('getPaintables')} and
          the components load the styles themselves. See the{' '}
          <a href={`${REPO}/blob/main/docs/validation/xlsx-pivots.md`}>pivot validation record</a>.
        </p>
      </Section>

      <Section id="conditional-formatting" title="Conditional formatting">
        <p>
          Excel conditional formatting is drawn in every view, print and export included: highlight rules (cell values,
          text, dates, blanks and errors, top and bottom, above and below average, duplicates), formula rules, colour scales,
          data bars and icon sets. Screen readers hear the result, for example “Data bar, 40% of range”.
        </p>
        <p>
          A rule is drawn only where it was checked against Excel's own rendering. Anything else keeps the cell's base
          formatting and is announced as “Conditional formatting unavailable”: for example some colour scales over hidden
          rows or merged cells, data bars with percent bounds, the star, rating and flag icon sets, and date rules once the
          workbook has stayed open past midnight. Try it in the <a href={href('demos/#scorecard')}>conditional formatting
          demo</a>; the full list is in the{' '}
          <a href={`${REPO}/blob/main/docs/validation/xlsx-cf.md`}>validation record</a>.
        </p>
      </Section>

      <Section id="charts" title="Charts">
        <p>
          Charts in Word, Excel and PowerPoint files are drawn by one engine, loaded the first time a document contains a
          chart. It reads the chart's saved values, the worksheet or the embedded workbook. External workbook links are
          never fetched.
        </p>
        <Table
          head={['Kind', 'Families']}
          rows={[
            ['Classic', 'bar and column, line, area, pie, doughnut, pie of pie, scatter, bubble, radar, contour, stock (3-D variants are drawn flat)'],
            ['Office 2016+', 'waterfall, funnel, treemap, sunburst, histogram, Pareto, box and whisker'],
            ['Shown another way', '3-D surface (a card); region maps (the file\'s fallback picture)'],
          ]}
        />
        <p>
          Axes (category, value, date, logarithmic, secondary), data labels, markers, trendlines, error bars, titles and
          legends are supported. A chart the engine cannot draw keeps the file's fallback picture, or shows a card; it is
          never silently blank.
        </p>
      </Section>

      <Section id="equations" title="Equations">
        <p>
          Equations in Word documents, on PowerPoint slides and on Excel sheets are drawn as math, in the STIX Two Math font
          that ships with officeview. They are drawn in every view: pages, the interactive spreadsheet viewer, print, and
          the slideshow of a local presentation, where an animation on an equation plays on the drawn equation. Search,
          copy, the word count and screen readers read the equation's text; parts the equation hides are left out of it.
        </p>
        <p>
          The math code and its font are a separate chunk, loaded the first time a document holding an equation is shown,
          and never for a document without one. To keep the earlier rendering, turn it off:
        </p>
        <Code>{`<OfficeFile data={source} officeMath={false} />`}</Code>
        <p>
          Off, a Word equation shows as its linear text in the paragraph's font (for example {c('E=mc^2')}), and a PowerPoint
          or Excel equation as the picture Office saved with it. The same happens if the math chunk or the font cannot be
          loaded. A streamed document follows its server's setting instead (see <a href="#streaming">Server streaming</a>).
          Try it in the <a href={href('demos/#equations')}>equations demo</a>.
        </p>
        <p>
          Hosts that call {c('getPaintables')} directly pass {c('officeMath: true')} in its options; there it is off by
          default. The math engine is published on its own as{' '}
          <a href="https://www.npmjs.com/package/@officeview/omml">@officeview/omml</a>, for drawing Office equations
          without the viewer; officeview bundles it, so there is nothing extra to install.
        </p>
      </Section>

      <Section id="fonts" title="Fonts">
        <p>
          Text is measured and drawn with the fonts available to the browser. When a document names a font the device does
          not have, the browser substitutes one, so line breaks can differ slightly from Office. Embedded fonts in the file
          are used where present.
        </p>
        <p>To make fallbacks deterministic, pin a chain:</p>
        <Code>{`<OfficeFile data={source} fallbackFonts={{ fallbackChain: ['Inter', 'Noto Sans'], cjkFallback: 'jp' }} />`}</Code>
        <p>
          {c('cjkFallback')} accepts {c("'sc' | 'tc' | 'hk' | 'jp' | 'kr'")} and puts that region's system CJK fonts first.
        </p>
      </Section>

      <Section id="shaping" title="Text shaping">
        <p>
          By default the browser shapes text. It always kerns and always sets standard ligatures, which Word does only
          when the document asks, and it depends on the fonts installed. {c('shaping')} hands the text to HarfBuzz:
          text in a family you supply a font for is measured by HarfBuzz and drawn as glyph outlines, so it looks the same
          in every browser and follows Word's own kerning, ligature, number-form and stylistic-set settings.
        </p>
        <Code>{`const shaping = useMemo(() => ({
  fonts: [
    { family: 'Carlito', data: carlitoRegular },          // ArrayBuffer of a .ttf or .otf
    { family: 'Carlito', bold: true, data: carlitoBold },
  ],
  aliases: { Calibri: 'Carlito' },  // draw Calibri text with Carlito
  fallback: ['Noto Sans'],          // tried for characters the run's font lacks
}), [carlitoRegular, carlitoBold])

<OfficeFile data={source} shaping={shaping} />`}</Code>
        <Table
          head={['Option', 'Type', 'Description']}
          rows={[
            [c('fonts'), c('ShapingFontSource[]'), <>Font files to shape and draw with: {c('family')}, optional {c('bold')} and {c('italic')}, and {c('data')} (TrueType or OpenType, not WOFF).</>],
            [c('aliases'), c('Record<string, string>'), 'Document family names that use another family\'s fonts.'],
            [c('fallback'), c('string[]'), 'Families tried in order for characters the run\'s own font lacks.'],
            [c('embedded'), c('boolean'), <>Use the fonts embedded in the document. Default true. Your own fonts and aliases come first; {c('false')} keeps the document's fonts from the shaper altogether, whatever a {c('registerFont')} adapter does.</>],
          ]}
        />
        <ul>
          <li>Text in a family with no font, or holding a character none of the fonts has, is drawn by the browser as before.</li>
          <li>Covers Word documents, PowerPoint slides, the text of shapes and Excel cells, on sheet pages and in the interactive sheet viewer (which counts the fonts against its memory budget). Charts, the slideshow player and streamed sheets still use the browser.</li>
          <li>Off by default. On, the shaper (about 260 kB gzipped) loads with the first document. Keep the options object stable with {c('useMemo')}.</li>
          <li>The published build reads HarfBuzz's WebAssembly from a {c('data:')} URL: a Content Security Policy must allow {c('data:')} in {c('connect-src')} and {c("'wasm-unsafe-eval'")} in {c('script-src')}.</li>
        </ul>
        <p>A working version is in the <a href={href('examples/#shaping')}>examples</a>.</p>
      </Section>

      <Section id="controller" title="Viewer controller" lead="Read and drive the open document from code: its outline, text, cells, search, position and running slideshow.">
        <p>
          The controller does what the reader can do, through the viewer's own find bar, highlights, tabs and scrolling, so
          what it does is what the reader sees. It works with the toolbar or find bar hidden. The{' '}
          <a href="#document-tools">document tools</a> for a language model are built on it.
        </p>
        <Note warn>
          <p>
            The controller is new in {c('officeview')} 0.13.0. A host that implements or mocks{' '}
            {c('OfficeViewerHandle')} must add a {c('controller()')} member.
          </p>
        </Note>
        <H3>Getting the controller</H3>
        <Code>{`import { useRef } from 'react'
import { OfficeFile, type OfficeViewerHandle } from 'officeview'

const viewer = useRef<OfficeViewerHandle>(null)

async function findRevenue() {
  const controller = await viewer.current!.controller()
  const outline = await controller.outline()
  if ('error' in outline) return console.warn(outline.error, outline.message)

  const found = await controller.search('revenue')
  if ('error' in found) return console.warn(found.error, found.message)
  if (found.total > 0) await controller.showMatch(0)
}

<OfficeFile ref={viewer} data={file} />`}</Code>
        <p>
          Every asynchronous method resolves; a failure is a {c('{ error, message }')} result, never a rejection. {c('controller()')} itself rejects if its code fails to load. Test with{' '}
          {c("'error' in result")}. {c('<OfficeFile>')} waits while it loads; {c('controller()')} rejects with an{' '}
          {c('Error')} whose message starts {c('not-ready:')} only if the load fails or the viewer unmounts first. A viewer
          has one controller, shared by every caller.
        </p>
        <H3>Methods</H3>
        <Table head={['Method', 'Returns', 'What it does']} rows={CONTROLLER_METHODS} />
        <p>
          A target is {c('{ page: number }')}, {c('{ slide: number }')} or {c('{ sheet: string | number }')}. All numbers are{' '}
          <strong>0-based</strong>: pages, slides, sheet indexes, match indexes and the {c('hidden')} list. (The tools in{' '}
          <a href="#document-tools">Document tools</a> count from 1.)
        </p>
        <H3>What moves the view</H3>
        <p>
          {c('outline()')}, {c('text()')} and {c('cells()')} never move the view unless you pass {c('reveal: true')}.{' '}
          {c('search()')} highlights its matches and brings the first one into view (on a workbook it can switch the sheet). {c('showMatch()')} and {c('goTo()')} scroll. While a show runs,{' '}
          {c('where().page')} is the show's page, and the view itself moves there when the show exits.
        </p>
        <H3>Copy protection and streamed documents</H3>
        <p>
          With {c('allowCopy={false}')}, {c('text()')} and {c('cells()')} answer {c('text-unavailable')}, {c('search()')}{' '}
          returns matches without snippets and {c('outline()')} says {c('copyAllowed: false')}.
        </p>
        <p>
          On a <a href="#streaming">streamed</a> document every {c('text()')} or {c('cells()')} call is one server copy
          operation, like a copy the reader makes: it is audited and counts against the session's copy quota and text rate.
          The server's copy policy applies to it, and {c('allowCopy={false}')} stops it even where the server allows copying.
        </p>
        <H3>Events and a new document</H3>
        <Code lang="ts">{`const off = controller.on((e) => {
  if (e.type === 'document') {
    off()
    // the viewer opened another document: ask for the controller again and subscribe to that one
  }
})`}</Code>
        <Table
          head={['Event', 'Means']}
          rows={[
            [c('{ type: "navigate", page, source }'), 'The current page changed.'],
            [c('{ type: "search", query, total, source }'), 'The search changed.'],
            [c('{ type: "slideshow", state }'), <>A show {c("'started'")} or {c("'ended'")}.</>],
            [c('{ type: "document", source: "user" }'), 'The viewer opened another document or went away.'],
          ]}
        />
        <p>
          {c('source')} is {c("'user'")} or {c("'controller'")}, so you can tell the reader's action from your own. After a{' '}
          {c('document')} event, in-flight calls and calls on the old controller answer {c('document-changed')}. Call{' '}
          {c('controller()')} again: it may return the same controller or another one. If it is another one, unsubscribe
          from the old one and subscribe to the new one.
        </p>
        <H3>Errors</H3>
        <p>{c('ViewerError')} is {c('{ error: code, message: string }')}. The codes:</p>
        <Table head={['Code', 'Meaning']} rows={CONTROLLER_ERRORS} />
        <H3>By document path</H3>
        <Table head={['Path', 'Notes']} rows={CONTROLLER_PATHS} />
        <p>
          When a stream session ends, every call answers {c('document-changed')} and one {c('document')} event is emitted.{' '}
          {c('controller()')} returns the same controller until the host reopens the document. A resume during a call
          answers {c('not-ready')}.
        </p>
        <H3>The running slideshow</H3>
        <p>
          {c('controller.slideshow()')} returns the running {c('ViewerShow')} of this viewer (started from the toolbar, F5 or{' '}
          {c('present()')}), or {c('null')}. Starting a show still needs a user gesture; driving one does not.
        </p>
        <Code lang="ts">{`const show = controller.slideshow()
if (show) {
  show.next()
  const err = show.goTo(4)            // 0-based, hidden slides counted; err is a ViewerError or undefined
  await show.ended                    // resolves when the show ends
}

// open a show on page 4 of a deck, local or streamed (call present() inside the click)
const from = controller.presentFrom?.(4)
if (typeof from === 'number') viewer.current?.present({ from })`}</Code>
        <Props head="ViewerShow" rows={[
          ['page', 'number', '', 'The current page, 0-based, hidden slides counted. After the show ended, or the viewer opened another document, the last page seen.'],
          ['next()', 'void', '', 'Next build or slide.'],
          ['previous()', 'void', '', 'Previous build or slide.'],
          ['goTo(page)', 'ViewerError | undefined', '', <>A hidden page, one outside the show's range or one out of range answers {c('no-such-page')}. After the show ended it answers {c('not-ready')}; after another document opened, {c('document-changed')}.</>],
          ['exit()', 'void', '', 'Ends the show.'],
          ['ended', 'Promise<void>', '', 'Resolves when the show ends.'],
          ['layer?()', 'HTMLElement | null', '', <>A container inside the show, above the slide, that a full-screen show includes. Never in the presenter preview, a captured slide or print. See <a href="#assistant-slideshow">In a slideshow</a>.</>],
          ['onSummon?(listener)', '() => void', '', <>Calls {c('listener')} when the person presses {c('A')} or picks “Assistant” in the show's corner menu. Returns an unsubscribe function.</>],
        ]} />
        <p>
          {c('presentFrom(page)')} maps a deck page to the {c('from')} that {c('present()')} takes. On a local deck it is the
          page itself; on a streamed deck it is the page's index among the shown slides, and a hidden page answers{' '}
          {c('no-such-page')}. It answers {c('not-supported')} on a viewer that is not a deck. {c('layer')}, {c('onSummon')} and {c('presentFrom')}
          are optional members, so a mock of the controller still fits.
        </p>
      </Section>

      <Section id="document-tools" title="Document tools" lead="@officeview/assistant turns the viewer into seven tools a language model can call. It makes no model call itself.">
        <Note>
          <p>
            Install it next to {c('officeview')}: {c('npm install @officeview/assistant')}. It needs an{' '}
            {c('officeview')} that has the <a href="#controller">controller</a>, 0.13.0 or later (peer dependency{' '}
            {c('>=0.13.0')}).
          </p>
        </Note>
        <p>
          The package has no runtime dependency and works with any provider that takes JSON Schema tool definitions. Give
          {' '}{c('tools.definitions')} to your model, and pass each tool call it makes to {c('tools.run')}.
        </p>
        <Code>{`import { createDocumentTools } from '@officeview/assistant'

const tools = createDocumentTools(viewerRef)              // a ref to <OfficeDoc> or <OfficeFile>
const result = await tools.run('get_text', { page: 2 })   // tools.definitions: [{ name, description, input_schema }]`}</Code>
        <p>
          {c('viewerRef')} is any {c('{ current: OfficeViewerHandle | null }')}, such as the ref you pass to{' '}
          {c('<OfficeFile ref>')}. Page, slide, match and sheet numbers count from <strong>1</strong>, in inputs and results,
          and slide numbers count hidden slides. A sheet is named by {c('sheet')} (its name) or {c('sheet_number')}.
        </p>
        <H3>The tools</H3>
        <Table head={['Tool', 'Input', 'Result', 'Cost']} rows={TOOL_ROWS} />
        <p>
          A workbook streamed in units mode has print pages, not named sheets: {c('get_cells')} and sheet targets answer{' '}
          {c('not-supported')}. When the document does not allow copying, no tool returns its text: {c('get_text')} and{' '}
          {c('get_cells')} answer {c('text-unavailable')}, {c('search')} returns no snippets and {c('get_outline')} reports{' '}
          {c('copy_allowed: false')}.
        </p>
        <H3>Caps</H3>
        <p>
          Every result is capped. A result that was cut says {c('truncated: true')}. The tool descriptions quote the values in
          force. Override any of them with {c('createDocumentTools(viewerRef, { limits: { textChars: 4000 } })')}.
        </p>
        <Table head={['Limit', 'Default', 'What it caps']} rows={LIMIT_ROWS} />
        <H3>Errors</H3>
        <p>
          {c('run')} resolves with the result or with {c('{ error, message, retry? }')}. It does not reject for anything a
          model or a document can cause, so hand an error object straight back to the model. The message is written for
          the model: numbers are the 1-based ones it used, and it is cut to 400 characters.
        </p>
        <Table head={['Code', 'Meaning']} rows={TOOL_ERRORS} />
        <p>
          The codes of the <a href="#controller">controller</a> pass through under the same names ({c('no-such-page')},{' '}
          {c('text-unavailable')}, {c('document-changed')} and the rest). Only {c('not-ready')} and {c('rate-limited')} carry{' '}
          {c('retry: true')}. The full list is in the <a href={ASSISTANT_README}>package README</a>.
        </p>
        <H3>A tool loop</H3>
        <p>
          Written against a generic {c('callModel(messages, tools)')} that returns text or a list of tool calls. Adapt the
          message shapes to your provider.
        </p>
        <Code lang="ts">{`import { createDocumentTools } from '@officeview/assistant'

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
    const results = await Promise.all(reply.toolCalls.map((call) => tools.run(call.name, call.input ?? {})))
    reply.toolCalls.forEach((call, i) => {
      messages.push({ role: 'tool', toolCallId: call.id, content: JSON.stringify(results[i]) })
    })
  }
  return 'Stopped after 10 turns.'
}`}</Code>
        <p>
          Calls that move the view run one at a time, in the order received; reads run alongside. Pass {c('{}')}, not{' '}
          {c('undefined')}, for a tool without input: {c("run('get_outline', undefined)")} answers {c('bad-input')}.
        </p>
        <H3>Cleaning up</H3>
        <p>
          Call {c('tools.dispose()')} when the page drops the tools object or makes a new one, for example because its
          options changed. It removes the object's listener from the viewer, ends a {c('slideshow')} {c('start')} that is
          waiting for the person, and makes every later {c('run')} answer {c('disposed')}.
        </p>
        <H3>Starting a slideshow</H3>
        <p>
          A browser starts a show only from a click, so the tools never call {c('present()')}. Without a hook,{' '}
          {c('slideshow')} {c('start')} answers {c('needs-user')} and asks the model to have the person press Present. With
          a {c('requestSlideshow')} hook, your page shows a button:
        </p>
        <Code>{`const tools = createDocumentTools(viewerRef, {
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
})`}</Code>
        <p>
          The hook resolves {c("'started'")} or {c("'dismissed'")}, or rejects. A rejected {c('present()')} reaches the model
          by its <a href="#slideshow">{c('SlideShowError')}</a> code. {c('signal')} aborts when {c('start')} stops waiting
          (it timed out, a show started another way, or another document opened), so the page can take its button down.{' '}
          {c('start')} waits up to {c('slideshowStartMs')}. The hook must not call {c('tools.run')} for a tool that moves
          the view: it would wait behind the {c('start')} that is waiting for the hook.
        </p>
        <p>
          {c('from')} is a 0-based deck index with hidden slides counted. On a streamed deck {c('present()')} counts shown
          slides only; {c('controller.presentFrom?.(from)')} does the mapping (see{' '}
          <a href="#controller">Viewer controller</a>). By hand, subtract the hidden pages below {c('from')} (the outline's{' '}
          {c('hidden')} list), and for a hidden target reject with {c('{ code: "invalid-slide" }')}, which {c('start')}{' '}
          answers as {c('no-such-page')}. A local deck can open on a hidden slide.
        </p>
        <H3>Rules for the host</H3>
        <ul>
          <li><strong>One tools object per viewer.</strong> The queue belongs to the tools object; two objects on one viewer do not wait for each other.</li>
          <li><strong>The viewer needs a height.</strong> {c('go_to')} and {c('show_match')} scroll the viewer; with no height they answer {c('not-moved')}.</li>
          <li><strong>A call stays with its document.</strong> If the host opens another document or points the ref at another viewer while a call waits or runs, it answers {c('document-changed')} and does nothing more. When the ref points at another viewer, make a new tools object.</li>
          <li><strong>Nothing is cached.</strong> Each call reads from the viewer, so a revoked copy permission or a new page count is seen on the next call.</li>
          <li><strong>Streamed documents.</strong> Each {c('get_text')} or {c('get_cells')} call, continuations included, is one server copy operation (see <a href="#controller">Viewer controller</a>).</li>
        </ul>
        <p>
          The <a href="#assistant-ui">Assistant UI</a> uses these tools and handles the hook for you. The full reference is the{' '}
          <a href={ASSISTANT_README}>package README</a>.
        </p>
      </Section>

      <Section id="assistant-ui" title="Assistant UI" lead="@officeview/assistant/ui adds a pencil button over the viewer that opens a chat, or a docked panel. You bring the model call.">
        <p>
          The UI shows the agent's reply as it streams, a line for every tool step, a Stop button while a turn runs, and a
          “Start slideshow” button when the agent asks for a show. It makes no network request and has no model or vendor
          SDK in it. It is part of the same package as the <a href="#document-tools">document tools</a>
          ({c('@officeview/assistant')}).
        </p>
        <Code>{`import { useRef } from 'react'
import { OfficeFile, type OfficeViewerHandle } from 'officeview'
import { OfficeAssistant, type Agent } from '@officeview/assistant/ui'
import 'officeview/style.css'

const agent: Agent = async function* ({ message, history, tools, signal }) {
  // Call your model with message, history and tools.definitions; run its tool calls with tools.run(name, input);
  // yield the reply's text as it streams (or return a Promise<string> instead).
  yield \`You said: \${message}\`
}

export function Viewer({ file }: { file: Uint8Array }) {
  const viewer = useRef<OfficeViewerHandle>(null)
  return (
    <div style={{ position: 'relative' }}>
      <OfficeFile ref={viewer} data={file} theme="dark" style={{ height: '80vh' }} />
      <OfficeAssistant viewer={viewer} agent={agent} theme="dark" />
    </div>
  )
}`}</Code>
        <p>
          {c('react')} and {c('react-dom')} ({c('>=18')}) are optional peer dependencies, used only by {c('/ui')}. TypeScript
          users need {c('@types/react')} installed. Importing and server rendering touch neither {c('document')} nor{' '}
          {c('window')}.
        </p>
        <H3>Props</H3>
        <Props rows={ASSISTANT_PROPS} />
        <H3>The Agent contract</H3>
        <Code lang="ts">{`type Agent = (turn: {
  message: string                      // what the person typed
  history: readonly AssistantMessage[] // earlier turns, oldest first
  tools: DocumentTools                 // this turn's tools: definitions and run(name, input)
  signal: AbortSignal                  // aborts on Stop, on unmount, or when viewer or limits change
}) => AsyncIterable<string> | Promise<string>

type AssistantStep = { tool: string; input: unknown; result: unknown }
type AssistantMessage =
  | { role: 'user'; text: string }
  | { role: 'assistant'; text: string; steps: AssistantStep[]; status: 'done' | 'stopped' | 'failed' }
  | { role: 'event'; event: 'document-changed' }`}</Code>
        <ul>
          <li>Yield text chunks as your model streams them, or resolve with the whole reply. It is shown as plain text: no HTML, Markdown or links, because a document can steer what the model writes.</li>
          <li>Every {c('tools.run')} call through the turn's {c('tools')} becomes a step, shown in order among the text. {c('history')} is provider-neutral; turn it into your provider's message list. The README has a sketch.</li>
          <li>An agent that throws or rejects ends the turn as failed and shows “The assistant ran into a problem.” The thrown value goes to {c('onError')} only, because it may carry provider details.</li>
          <li>When the viewer opens another document, the conversation is kept and an event is added, shown as “A different document is open now”, so earlier page numbers are not misread.</li>
          <li>A new {c('agent')} or {c('onError')} is picked up on the next turn and restarts nothing.</li>
        </ul>
        <H3>Stop</H3>
        <p>
          Stop aborts {c('signal')}, calls {c('return()')} on your iterator, ends the turn as stopped and disposes the turn's
          tools: later calls answer {c("{ error: 'stopped' }")}, add no step and never move the view. The next turn gets
          fresh tools. {c('signal')} aborts only on Stop or when the conversation ends (unmount, or a new {c('viewer')} or{' '}
          {c('limits')}). A tool call the controller already started still completes its own move.
        </p>
        <H3>Starting a slideshow</H3>
        <p>
          When the agent calls {c('slideshow')} {c('start')}, the conversation shows “Start slideshow” and “Not now”.
          “Start slideshow” calls {c('present()')} inside the click, on the right slide (a streamed deck with hidden slides is
          mapped through the controller). “Not now” answers {c('needs-user')}. If {c('present()')} fails, for example with{' '}
          {c('allowPresent={false}')}, focus returns to the input.
        </p>
        <H3>Step lines</H3>
        <p>
          Each step is one line written from the tool's name, input and result: “Searching for 'Q3 revenue'…”, “3 matches for
          'Q3 revenue'”, “Reading page 2”, “Went to slide 4”. A line never includes document text, only numbers and what the
          model typed (cut to 60 characters). {c('describeStep(step, phase)')} is exported to reuse the lines.
        </p>
        <H3>The pencil</H3>
        <p>
          The pencil shows what the assistant is doing, and its accessible name follows the state. Each state also has its own
          drawn cue, so none relies on colour alone, and reduced motion shows stills only.
        </p>
        <Table head={['State', 'When', 'Name']} rows={PENCIL_STATES} />
        <p>
          {c('<Pencil state size? point? />')}, {c('createAssistantSession')} and {c('describeStep')} are exported for hosts that
          build their own UI. A standalone {c('<Pencil>')} outside an assistant root uses the light defaults; on a dark page
          set {c('--ov-assistant-limb')} and {c('--ov-assistant-ink')}.
        </p>
        <H3>Theming</H3>
        <p>
          The assistant uses the viewer's tokens ({c('--ov-color-*')}, {c('--ov-radius-*')}, {c('--ov-text-*')},{' '}
          {c('--ov-font-*')} and others, see <a href="#theming">Theming</a>). Its root carries {c('data-ov-theme-root')}, so a
          host that re-brands the viewer by overriding the tokens on {c('[data-ov-theme-root]')} re-brands the assistant too.
          Class names start with {c('ov-assistant-')}. The stylesheet is a string injected once per document as a{' '}
          {c('<style>')} element, so there is no CSS file to import. A page with a strict CSP must allow it (see{' '}
          <a href={href('guides/#csp')}>Content Security Policy</a>).
        </p>
        <p>The pencil's colours are custom properties you can set on the assistant or any ancestor:</p>
        <Table head={['Property', 'Default', 'Draws']} rows={PENCIL_TOKENS} />
        <p>
          Change {c('--ov-assistant-body')}, {c('--ov-assistant-ink')} and {c('--ov-assistant-glove')} together: the ink is
          drawn on the barrel, so changing one alone can drop the contrast. {c('--ov-assistant-limb')} and the accent sit on
          your surface and should keep 3:1 against it.
        </p>
        <H3>Accessibility</H3>
        <ul>
          <li>Everything works from the keyboard. The pencil button has a name and {c('aria-expanded')}. Opening the popover focuses the input. Enter sends, Shift+Enter starts a new line, and Esc closes the popover while focus is in the assistant.</li>
          <li>The conversation is a {c('role="log"')} with {c('aria-live="polite"')}. Send turns into Stop while a turn runs, on the same button, so focus stays put.</li>
          <li>The in-show callout is a non-modal {c('role="dialog"')} named by its title; its latest line is a polite live region.</li>
          <li>With {c('prefers-reduced-motion: reduce')} the pencil shows stills only and the callout has no animation.</li>
        </ul>
        <H3>Rules for the host</H3>
        <ul>
          <li><strong>Floating needs a positioned box.</strong> The pencil sits in the bottom-right corner of the nearest positioned ancestor. Wrap the viewer and the assistant in a {c('position: relative')} box. A docked assistant is a column you place; it fills its container's height.</li>
          <li><strong>Pass the same {c('theme')} to both.</strong> The viewer sets its theme on its own root, which a sibling does not inherit.</li>
          <li><strong>{c('viewer')} must be a stable ref</strong>, from {c('useRef')}. A different ref object starts a new conversation, so an inline {c('{ current: handle }')} would start one on every render. If a handle starts pointing at another viewer, remount the assistant.</li>
          <li><strong>One assistant per viewer.</strong> Each has its own tools object, and two on one viewer do not wait for each other's moves.</li>
          <li><strong>The viewer needs a height</strong>, as for the tools.</li>
          <li><strong>Changing {c('limits')} starts a new conversation.</strong> {c('limits')} is compared by value, so an equal inline object is fine.</li>
          <li><strong>During a slideshow</strong> the show covers the floating assistant. The person summons it into the show (see <a href="#assistant-slideshow">In a slideshow</a>).</li>
        </ul>
      </Section>

      <Section id="assistant-slideshow" title="In a slideshow" lead="While a show runs, the person can summon the assistant into it, in the window or full screen.">
        <p>
          This needs an {c('officeview')} whose {c('ViewerShow')} has {c('layer()')} and {c('onSummon()')} (see{' '}
          <a href="#controller">Viewer controller</a>). With an older one the show covers the assistant until it ends. It works
          for local and streamed shows.
        </p>
        <ul>
          <li><strong>Summon.</strong> Press {c('A')} (no Ctrl, Alt or Meta, and not while typing in a text field), or move the pointer: a small menu button appears in the show's bottom-left corner, and its “Assistant” item summons too. The button hides after 3 s without pointer movement, and Tab reaches it. {c('A')} also works over a black, white or paused screen, and does not resume it. Without an {c('<OfficeAssistant>')}, {c('A')} does nothing and there is no menu.</li>
          <li><strong>What appears.</strong> A round pencil button in the show's bottom-right corner, and a callout above it with the title, the latest reply text or step line (a polite live region), and an input with Send, or Stop while a turn runs. The input gets focus. The callout keeps no history: the full conversation is in the popover or panel after the show, and a turn started in the show continues there.</li>
          <li><strong>Keys.</strong> No key typed in the callout acts on the show: Space, N, P, digits, B and W type into the input. Steps from the agent ({c('slideshow')} {c('next')}, {c('go_to')}) still move the show.</li>
          <li><strong>Hide.</strong> Use the callout's × (“Hide assistant”), a click on the in-show pencil, or {c('A')} with focus outside the input. Esc in the input clears it when it holds text. Esc in an empty input hides the callout and gives focus back to the show, where a second Esc ends the show. A held Esc counts once.</li>
          <li><strong>Esc in full screen.</strong> In a show presenting in the window, Esc works as above. In full screen the browser itself leaves full screen on Esc, which ends the show. While the callout is up, the assistant asks for <a href="https://developer.mozilla.org/en-US/docs/Web/API/Keyboard_API">Keyboard Lock</a> on Esc (Chromium browsers), so the first Esc reaches the callout. Elsewhere, or if the lock is refused, hide the callout with ×, the pencil or {c('A')}. The lock is released when the callout hides or the show ends.</li>
          <li><strong>Not in the presenter preview, captures or print.</strong> The callout lives in the show's own layer, which is never in the presenter window's audience preview, a captured slide or print. While Presenter View is swapped in on a single screen (Alt+F5), the layer and the corner menu are hidden.</li>
          <li><strong>Docked.</strong> With {c('placement="docked"')} the panel stays beside a show presenting in the window while the callout is up. Both show the same conversation, and a message sent while a turn runs is ignored.</li>
          <li><strong>One assistant per viewer.</strong> Two would each open a callout in the show and share its Keyboard Lock.</li>
        </ul>
        <p>When the show ends with the callout open, the callout goes and the floating pencil comes back.</p>
      </Section>

      <Section id="low-level" title="Low-level API" lead="For hosts that parse or paint documents themselves. The components use these internally.">
        <H3>Parsing</H3>
        <Code lang="ts">{`import { OfficePackage, parseDocx, parseXlsx, parsePptx, parseOdt, parseRtf, isRtf } from 'officeview'

const pkg = await OfficePackage.load(bytes)   // the zip, with a cached part reader
const docx = await parseDocx(pkg)
const xlsx = await parseXlsx(pkg, { valuePolicy: 'engine' })   // or 'cached': saved values only
// parseXlsx(pkg, { shareCellStyles: true }): cells with one format share one style object (do not mutate it)
const pptx = await parsePptx(pkg)
const odt  = await parseOdt(pkg)              // a DocxDocument
const rtf  = parseRtf(bytes)                  // RTF is not a zip; isRtf(bytes) tests for it`}</Code>
        <H3>Painting</H3>
        <p>
          {c('getPaintables(doc, options?)')} turns any parsed document into page-sized units, each with a {c('spec')}{' '}
          ({c('widthPx')}, {c('heightPx')}) and a {c('paint(ctx)')} function. It prepares embedded fonts, images and charts first.
          Call {c('dispose()')} on the result when you no longer paint from it.
        </p>
        <Code lang="ts">{`import { getPaintables } from 'officeview'

const pages = await getPaintables(doc, { watermark: { text: 'DRAFT' }, officeMath: true })
for (const page of pages) {
  const canvas = document.createElement('canvas')
  canvas.width = page.spec.widthPx * devicePixelRatio
  canvas.height = page.spec.heightPx * devicePixelRatio
  const ctx = canvas.getContext('2d')!
  ctx.scale(devicePixelRatio, devicePixelRatio)
  page.paint(ctx)
}
pages.dispose()`}</Code>
        <p>Format-specific functions are exported too:</p>
        <Table
          head={['Function', 'Purpose']}
          rows={[
            [c('layoutDocx(doc, measure)'), 'Line-break and paginate a Word, ODT or RTF document into PageLayout[].'],
            [c('renderPages(pages, ctx, images?)'), 'Paint laid-out pages.'],
            [c('computeMetrics(sheet) / renderSheet(sheet, ctx, metrics?)'), 'Measure and paint a worksheet.'],
            [c('slideMetrics(doc) / renderSlide(slide, ctx, metrics?, images?)'), <>Measure and paint a slide. Await {c('enrichSlideAppearance(doc)')} first for backgrounds and master artwork.</>],
            [c('buildTextIndex(paintables) / findMatches(index, query)'), 'The search index the viewer uses.'],
            [c('renderPageBitmap(worker, request)'), <>Render a page to an {c('ImageBitmap')} in a worker ({c('officeview/worker')}). {c('isWorkerRenderSupported()')} checks for OffscreenCanvas.</>],
            [c('protectionFromHeaders(headers) / watermarkFromHeaders(headers)'), 'Read the server headers yourself.'],
            [c('clampZoom, stepZoom, zoomAt, …'), 'The zoom maths behind the viewer, for custom controls.'],
            [c('preloadCharts() / preloadSparklines() / preloadTableStyles()'), <>Load the lazy chart, sparkline and table-style code before calling {c('renderSheet')} or {c('renderSlide')} directly. {c('getPaintables')} loads them itself.</>],
          ]}
        />
      </Section>

      <Section id="types" title="Types">
        <p>All public types are exported from {c("'officeview'")}. The ones you are most likely to use:</p>
        <Code lang="ts">{`import type {
  OfficeFileProps, OfficeDocProps,           // component props
  OfficeViewerHandle, SlideShowSession,      // slideshow control
  ViewerController, ViewerShow, ViewerError, // the controller
  ViewerOutline, ViewerCells, ViewerTarget,  // what it takes and returns
  ViewerSearchResult, ViewerPosition, ViewerEvent,
  SlideShowErrorCode, SlideShowDiagnostic,
  ByteSource, HttpSource, Progress,          // loading
  StreamSource,                              // server streaming
  WatermarkOptions, ProtectionPolicy,        // protection
  DocxDocument, XlsxDocument, PptxDocument,  // parsed models
  Paintable, PaintableArray, PaintOptions,   // painting
} from 'officeview'`}</Code>
        <Code lang="ts">{`interface SlideShowDiagnostic {
  code: string
  slideIndex?: number
  effect?: string
  message: string
}`}</Code>
      </Section>

      <Section id="limitations" title="Known limitations">
        <ul>
          <li>Text is laid out with the browser's {c('measureText')}, so line breaks can differ slightly from Word. Word documents can opt in to <a href="#shaping">HarfBuzz shaping</a>.</li>
          <li>Floating images are positioned from their anchor but text does not yet wrap around them.</li>
          <li>An equation inside a legacy (VML) text box in a Word document is not shown, and is reported with an {c('unsupported-math')} diagnostic.</li>
          <li>RTF skips vector metafiles ({c('\\emfblip')}, {c('\\wmetafile')}), drawing shapes, fields and embedded objects, and flattens nested tables.</li>
          <li>ODT does not render text boxes, vector shapes, multi-column text or nested tables.</li>
          <li>3-D transitions and Morph are close look-alikes of PowerPoint, not frame-exact copies. There is no pen or laser pointer.</li>
          <li>The interactive spreadsheet viewer is experimental; Safari, physical touch devices and VoiceOver have not been verified.</li>
          <li>Conditional formatting that Excel's rendering has not verified keeps its base formatting. Pivot changes Excel was not measured on are refused.</li>
          <li>A streamed document has no zoom, and needs a server that speaks officeview's stream protocol.</li>
          <li>Copy and print prevention and watermarks are deterrents, not DRM.</li>
        </ul>
        <p>
          The full list, with validation records, is in the <a href={`${REPO}#readme`}>README</a> and{' '}
          <a href={`${REPO}/tree/main/docs/validation`}>docs/validation</a>. Please report problems on{' '}
          <a href={`${REPO}/issues`}>GitHub</a>.
        </p>
      </Section>
    </>
  )
}

// ---------------------------------------------------------------------------

mount('docs', <DocShell nav={NAV} label="Documentation"><Content /></DocShell>)
