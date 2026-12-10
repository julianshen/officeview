import type { WatermarkOptions } from 'officeview'
import { href } from './layout'

export type Format = 'docx' | 'xlsx' | 'pptx' | 'odt' | 'rtf'

export interface Sample {
  id: string
  title: string
  format: Format
  file: string
  summary: string
  /** What to try in the viewer. */
  tryThis: string[]
  props?: { interactiveSheets?: boolean; watermark?: WatermarkOptions; allowCopy?: boolean; allowPrint?: boolean }
  /** The JSX shown under the demo. */
  code: string
}

export const sampleUrl = (s: Sample) => href(`samples/${s.file}`)

export const SAMPLES: Sample[] = [
  {
    id: 'report',
    title: 'Quarterly business review',
    format: 'docx',
    file: 'quarterly-review.docx',
    summary: 'A four-page Word report: paragraph and heading styles, KPI cards, banded tables with a repeating header row, an inline figure, bulleted and numbered lists, and a header and footer with live page numbers.',
    tryThis: ['Press Ctrl/⌘ + F and search for "revenue".', 'Drag across text to select it, then copy.', 'Pinch, Ctrl + scroll or use the toolbar to zoom.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/quarterly-review.docx' }

<OfficeFile data={source} />`,
  },
  {
    id: 'launch',
    title: 'Product launch deck',
    format: 'pptx',
    file: 'product-launch.pptx',
    summary: 'A six-slide PowerPoint deck with master and layout backgrounds, a table, click builds, speaker notes and a sequence of transitions: Push, Vortex and Prism (3-D, drawn with WebGL2), Morph and Curtains.',
    tryThis: ['Click Present in the toolbar (or press F5 with the viewer focused).', 'Advance with → or a click; Esc ends the show.', 'Choose Presenter View from the Present menu to see the notes.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/product-launch.pptx' }

const viewer = useRef<OfficeViewerHandle>(null)

<button onClick={() => viewer.current?.present({ from: 'beginning' })}>
  Present
</button>
<OfficeFile ref={viewer} data={source} />`,
  },
  {
    id: 'ledger',
    title: 'Interactive sales ledger',
    format: 'xlsx',
    file: 'sales-ledger.xlsx',
    summary: 'A 2,500-row order ledger opened in the interactive spreadsheet viewer: frozen header row, tiled rendering, absolute zoom, sorting and filtering by column, and workbook-wide find. Sorting and filtering are view-only.',
    tryThis: ['Open a column header menu to sort or filter (try Region).', 'Select a range and copy it into another app.', 'Press Ctrl/⌘ + F to search the whole sheet.'],
    props: { interactiveSheets: true },
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/sales-ledger.xlsx' }

<OfficeFile
  data={source}
  interactiveSheets
  viewerWorker={() => new Worker(new URL('./viewer-worker.ts', import.meta.url), { type: 'module' })}
/>`,
  },
  {
    id: 'budget',
    title: 'Operating budget',
    format: 'xlsx',
    file: 'operating-budget.xlsx',
    summary: 'A two-sheet workbook in page mode: merged title cells, styled header rows, currency and percentage number formats, borders, and formulas evaluated by the built-in engine.',
    tryThis: ['Scroll down to reach the Headcount sheet.', 'Compare the totals: they are formulas, recalculated on load.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/operating-budget.xlsx' }

<OfficeFile data={source} />`,
  },
  {
    id: 'sparklines',
    title: 'KPI trends with sparklines',
    format: 'xlsx',
    file: 'sparkline-dashboard.xlsx',
    summary: 'A compact, fictional KPI dashboard over irregular checkpoints with three regional sales lines on a shared scale, negative booking columns, win/loss plan results, and a retention line plotted against uneven dates. A second sheet shows one sparkline per setting: line, column and win/loss types; markers; high, low, first and last points; negative columns and win/loss bars; gaps, connected or zero empty cells; a date axis; a custom scale; right-to-left; and custom colours.',
    tryThis: ['Compare the regional lines: they share one vertical scale.', 'Find the negative bookings (red columns) and the missed plans (red win/loss bars).', 'Switch to the Settings sheet: each row names the setting its sparkline uses.'],
    props: { interactiveSheets: true },
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/sparkline-dashboard.xlsx' }

<OfficeFile data={source} interactiveSheets />`,
  },
  {
    id: 'pivot',
    title: 'Pivot table and table styles',
    format: 'xlsx',
    file: 'sales-pivot.xlsx',
    summary: 'A pivot table that sums an order table by region and product, drawn in a built-in pivot style, and the order table itself in a built-in table style. In the interactive viewer the pivot can be changed: the file is never modified.',
    tryThis: ['Click a − button to collapse a region, or use the Row Labels dropdown to filter or sort.', 'Open the field list with Pivot fields in the toolbar, and choose Move Up from Product\'s Actions menu to group the regions under each product.', 'Choose Reset to saved view to go back to the file\'s layout.', 'Switch to the Orders sheet to see the table style.'],
    props: { interactiveSheets: true },
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/sales-pivot.xlsx' }

<OfficeFile data={source} interactiveSheets />`,
  },
  {
    id: 'scorecard',
    title: 'Conditional formatting',
    format: 'xlsx',
    file: 'store-scorecard.xlsx',
    summary: 'A store scorecard with data bars, a three-colour scale, an arrow icon set, a "greater than" highlight and a top-3 rule, drawn as Excel draws them. A rule Excel\'s own rendering has not verified keeps the cell\'s base formatting instead of a guess.',
    tryThis: ['Compare the colour scale on "vs target" with the data bars on Sales.', 'Returns over 5% are highlighted; the three best growth figures are green.', 'Zoom in: bars, colours and icons are redrawn at every zoom level.'],
    props: { interactiveSheets: true },
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/store-scorecard.xlsx' }

<OfficeFile data={source} interactiveSheets />`,
  },
  {
    id: 'charts',
    title: 'Chart gallery',
    format: 'docx',
    file: 'chart-gallery.docx',
    summary: 'Every chart family the engine draws natively, in one Word document: column, bar, line, area, pie, doughnut, scatter, bubble, radar, stock and combination charts, plus the Office 2016 waterfall, funnel, histogram, Pareto, box-and-whisker, treemap and sunburst.',
    tryThis: ['Scroll through the pages; each chart names its family in its title.', 'Zoom in: charts are redrawn sharply at every zoom level.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/chart-gallery.docx' }

<OfficeFile data={source} />`,
  },
  {
    id: 'equations',
    title: 'Equations in Word',
    format: 'docx',
    file: 'equations.docx',
    summary: 'Word equations drawn as math in STIX Two Math: fractions and roots, sub- and superscripts, sums, products and integrals with limits, matrices, an aligned equation array, delimiters and accents, an equation inside a sentence, and long display equations that wrap. The math font loads only for documents that hold an equation.',
    tryThis: ['Press Ctrl/⌘ + F and search for "lim" or "sin": equation text is found like any other text.', 'Drag across an equation to select it, then copy: it pastes as linear text.', 'Zoom in: equations are redrawn sharply at every zoom level.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/equations.docx' }

// Equations are drawn as math by default.
<OfficeFile data={source} />

// Opt out: Word equations show as linear text (E=mc^2).
<OfficeFile data={source} officeMath={false} />`,
  },
  {
    id: 'equations-slides',
    title: 'Equations on slides',
    format: 'pptx',
    file: 'equations.pptx',
    summary: 'A PowerPoint deck with equations in its text boxes: inline in a sentence and in display style, with sums and integrals, a limit, matrices, an equation array, accents and a long equation that shrinks to fit its box. They are drawn in the slideshow too.',
    tryThis: ['Press Ctrl/⌘ + F and search for "sin": the equation text is searchable.', 'Select an equation\'s text and copy it.', 'Click Present to see the equations in the slideshow.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/equations.pptx' }

// Equations are drawn as math by default.
<OfficeFile data={source} />

// Opt out: each equation shows the fallback PowerPoint saved with it.
<OfficeFile data={source} officeMath={false} />`,
  },
  {
    id: 'wordart',
    title: 'WordArt text warps',
    format: 'pptx',
    file: 'wordart.pptx',
    summary: 'A PowerPoint deck of WordArt: ten preset text warps (arches, waves, curves, inflate, deflate and slants), and gradient fills, outlines and shadows on text, alone and together on a warp. The text stays real text.',
    tryThis: ['Page through the warp gallery: each preset is named under its sample.', 'Press Ctrl/⌘ + F and search for "Wave": warped text is searchable.', 'Click Present to see the warps in the slideshow.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/wordart.pptx' }

<OfficeFile data={source} />`,
  },
  {
    id: 'wordart-word',
    title: 'WordArt in Word',
    format: 'docx',
    file: 'wordart.docx',
    summary: 'A Word document with WordArt shapes placed in its text, as Word saves them: each with a text warp (Arch Down, Wave 1, Inflate and Slant Up), a gradient fill, an outline and, on two of them, a shadow.',
    tryThis: ['Compare the four warps: arch, wave, inflate and slant.', 'Press Ctrl/⌘ + F and search for "Relay": WordArt text is searchable.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/wordart.docx' }

<OfficeFile data={source} />`,
  },
  {
    id: 'protected',
    title: 'Watermarked and protected',
    format: 'docx',
    file: 'quarterly-review.docx',
    summary: 'The same report with a tiled CONFIDENTIAL watermark painted into each page, and with copying and printing turned off. These are deterrents, not DRM. A server can impose both with response headers.',
    tryThis: ['Try to select text or press Ctrl/⌘ + C: nothing is copied.', 'Notice there is no Copy or Print button in the toolbar.'],
    props: { watermark: { text: 'CONFIDENTIAL', placement: 'tile', rotate: -45, opacity: 0.12, color: '#c50f1f' }, allowCopy: false, allowPrint: false },
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/quarterly-review.docx' }

<OfficeFile
  data={source}
  watermark={{ text: 'CONFIDENTIAL', placement: 'tile', opacity: 0.12, color: '#c50f1f' }}
  allowCopy={false}
  allowPrint={false}
/>`,
  },
  {
    id: 'odt',
    title: 'Writer meeting notes',
    format: 'odt',
    file: 'design-review.odt',
    summary: 'An OpenDocument Text file with headings, styled runs, a bulleted list, a table with a header row, and a footer with a page-number field. ODT is laid out by the same engine as Word.',
    tryThis: ['Search and selection work exactly as they do for Word files.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/design-review.odt' }

<OfficeFile data={source} />`,
  },
  {
    id: 'rtf',
    title: 'RTF letter',
    format: 'rtf',
    file: 'beta-welcome.rtf',
    summary: 'A Rich Text Format letter with an embedded PNG logo, font and colour tables, paragraph spacing, a shaded table, and a Unicode escape, parsed straight from the RTF byte stream.',
    tryThis: ['RTF is detected from its bytes: the same component opens it with no extra options.'],
    code: `// Created once, outside the component: a new object would reload the file.
const source = { url: '/files/beta-welcome.rtf' }

<OfficeFile data={source} />`,
  },
]

export const FORMAT_LABEL: Record<Format, string> = { docx: 'Word', xlsx: 'Excel', pptx: 'PowerPoint', odt: 'Writer', rtf: 'RTF' }
