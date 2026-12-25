/**
 * Viewer chrome (search bar, zoom controls) around both viewers: Ctrl/Cmd+wheel
 * page-zoom suppression over the whole viewer, spreadsheet print rules, and
 * the search row's fit in narrow viewers.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { SearchBar, ZoomControls } from '../src/components/viewerControls'
import { buttonCls, iconButtonCls, inputBaseCls } from '../src/components/ui/kit'
import { PagedToolbar, type PagedToolbarProps } from '../src/components/paged/PagedToolbar'
import type { PaintableArray } from '../src/render/paint'
import { workbookOf } from './helpers/xlsx-find'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { parseXlsx } from '../src/xlsx/parse'
import { buildDocx, buildXlsx } from '../src/testdata/ooxml-builders'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'

afterEach(() => { cleanup(); vi.restoreAllMocks() })

const docx = async () => parseDocx(await OfficePackage.load(await buildDocx([{ runs: [{ text: 'chrome' }] }])))
const xlsx = async () => parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }])))

function zoomWheelPrevented(target: Element): boolean[] {
  return ['ctrlKey', 'metaKey'].map(modifier => {
    const event = new WheelEvent('wheel', { deltaY: -100, [modifier]: true, bubbles: true, cancelable: true })
    act(() => { target.dispatchEvent(event) })
    return event.defaultPrevented
  })
}

describe('Ctrl/Cmd+wheel never zooms the browser page over any part of the viewer', () => {
  it('page viewer: over the search bar and the zoom controls', async () => {
    const ui = render(<OfficeDoc document={await docx()} />)
    await waitFor(() => expect(ui.container.querySelector('canvas')).toBeTruthy())
    expect(zoomWheelPrevented(await ui.findByRole('searchbox', { name: 'Search document' }))).toEqual([true, true])
    expect(zoomWheelPrevented(ui.getByRole('button', { name: 'Zoom in' }))).toEqual([true, true])
    expect(zoomWheelPrevented(ui.getByRole('toolbar', { name: 'Document toolbar' }))).toEqual([true, true])
  })

  it('spreadsheet viewer: over the search bar and the zoom controls', FIRST_PAINT_TEST, async () => {
    const ui = render(<OfficeDoc document={await xlsx()} interactiveSheets />)
    await waitFor(() => expect(ui.getAllByRole('gridcell', { name: /^A1,/ })[0]).toBeTruthy(), FIRST_PAINT_WAIT)
    expect(zoomWheelPrevented(ui.getByRole('searchbox', { name: 'Search document' }))).toEqual([true, true])
    expect(zoomWheelPrevented(ui.getByRole('button', { name: 'Zoom in' }))).toEqual([true, true])
  })
})

/** jsdom never applies `@media print`: evaluate the installed print rules
 * (and plain rules) against an element, !important winning, last rule wins. */
function printDisplay(el: Element): string | undefined {
  let best: { important: boolean; value: string } | undefined
  for (const style of Array.from(document.querySelectorAll('style'))) {
    for (const rule of Array.from(style.sheet?.cssRules ?? [])) {
      const media = (rule as CSSMediaRule).media
      const rules = media ? (media.mediaText.includes('print') ? Array.from((rule as CSSMediaRule).cssRules) : []) : [rule]
      for (const r of rules as CSSStyleRule[]) {
        if (!r.style?.display || !el.matches(r.selectorText)) continue
        const important = r.style.getPropertyPriority('display') === 'important'
        if (!best || important || !best.important) best = { important, value: r.style.display }
      }
    }
  }
  return best?.value
}
function printed(el: Element | null): boolean {
  for (let node = el; node; node = node.parentElement) if (printDisplay(node) === 'none') return false
  return true
}

const sheetDoc = () => workbookOf([{ sheetId: 'A', cells: [{ row: 0, col: 0, value: 'Name' }, { row: 1, col: 0, value: 'beta' }] }])

describe('spreadsheet print mode', () => {
  it('hides the floating search and zoom controls in print', async () => {
    const print = vi.spyOn(window, 'print').mockImplementation(() => {})
    const ui = render(<InteractiveSheetDoc doc={sheetDoc()} />)
    const search = ui.getByRole('searchbox', { name: 'Search document' }), zoom = ui.getByRole('button', { name: 'Zoom in' })
    // a browser-menu print shows the notice, not the chrome
    expect(printed(ui.getByTestId('officeview-sheet-print-notice'))).toBe(true)
    expect(printed(search)).toBe(false)
    expect(printed(zoom)).toBe(false)
    let during: boolean[] = []
    print.mockImplementation(() => { during = [printed(search), printed(zoom), printed(ui.getByTestId('officeview-sheet-print-pages'))] })
    fireEvent.keyDown(ui.getByRole('region', { name: 'Spreadsheet viewer' }), { key: 'p', ctrlKey: true })
    await waitFor(() => expect(print).toHaveBeenCalled())
    expect(during).toEqual([false, false, true])
  })

  it('print rules are scoped per viewer: printing one never prints the other', async () => {
    const print = vi.spyOn(window, 'print').mockImplementation(() => {})
    const ui = render(<><InteractiveSheetDoc doc={sheetDoc()} /><InteractiveSheetDoc doc={sheetDoc()} /></>)
    const [a, b] = ui.getAllByRole('region', { name: 'Spreadsheet viewer' })
    const notice = (root: Element) => root.querySelector('[data-testid="officeview-sheet-print-notice"]')
    const screen = (root: Element) => root.querySelector('[data-officeview-sheet-screen]')
    // a browser-menu print of the page labels both viewers
    expect([printed(notice(a)), printed(notice(b))]).toEqual([true, true])
    expect([printed(screen(a)), printed(screen(b))]).toEqual([false, false])
    let during: boolean[] = []
    print.mockImplementation(() => { during = [printed(a.querySelector('[data-testid="officeview-sheet-print-pages"]')), printed(screen(a)), printed(notice(b)), printed(screen(b)), printed(b)] })
    fireEvent.keyDown(a, { key: 'p', ctrlKey: true })
    await waitFor(() => expect(print).toHaveBeenCalled())
    // A prints its pages; B contributes neither its notice nor its screen
    expect(during).toEqual([true, false, false, false, false])
    act(() => { window.dispatchEvent(new Event('afterprint')) })
    expect([printed(notice(a)), printed(notice(b))]).toEqual([true, true])
  })

  it('one document-wide print owner: overlapping preparations without afterprint never blank the printout', async () => {
    // Codex review repro: A and B both prepare, A prints and no afterprint
    // arrives, then B prints. The latest starter owns the printout.
    const lease = () => Object.assign([{ spec: { widthPx: 10, heightPx: 10 }, paint: vi.fn() }], { dispose: vi.fn(), fontDiagnostics: [] }) as unknown as PaintableArray
    let resolveA!: () => void, resolveB!: () => void
    const waitA = new Promise<void>(resolve => { resolveA = resolve }), waitB = new Promise<void>(resolve => { resolveB = resolve })
    const pages = (root: Element) => root.querySelector('[data-testid="officeview-sheet-print-pages"]')
    const during: boolean[][] = []
    const print = vi.spyOn(window, 'print').mockImplementation(() => { during.push([a, b].map(root => printed(pages(root)))) })
    const ui = render(<><InteractiveSheetDoc doc={sheetDoc()} printLoader={async () => { await waitA; return lease() }} /><InteractiveSheetDoc doc={sheetDoc()} printLoader={async () => { await waitB; return lease() }} /></>)
    const [a, b] = ui.getAllByRole('region', { name: 'Spreadsheet viewer' })
    fireEvent.keyDown(a, { key: 'p', ctrlKey: true }); fireEvent.keyDown(b, { key: 'p', ctrlKey: true })
    await act(async () => { resolveA(); await new Promise(resolve => setTimeout(resolve, 0)) })
    await act(async () => { resolveB(); await new Promise(resolve => setTimeout(resolve, 0)) })
    expect(print).toHaveBeenCalledTimes(2)
    expect(during).toEqual([[true, false], [false, true]])
    expect(document.querySelectorAll('[data-officeview-sheet-print-owner]')).toHaveLength(1)
    // afterprint (or unmount) releases the owner: browser-menu print labels both again
    act(() => { window.dispatchEvent(new Event('afterprint')) })
    expect(document.querySelectorAll('[data-officeview-sheet-print-owner]')).toHaveLength(0)
    expect([a, b].map(root => printed(root.querySelector('[data-testid="officeview-sheet-print-notice"]')))).toEqual([true, true])
  })

  it('a print-denied viewer hides only itself (with its chrome), never an allowed viewer', () => {
    const ui = render(<><InteractiveSheetDoc doc={sheetDoc()} allowPrint={false} /><InteractiveSheetDoc doc={sheetDoc()} /></>)
    const [denied, allowed] = ui.getAllByRole('region', { name: 'Spreadsheet viewer' })
    const search = (root: Element) => root.closest('[data-officeview-sheet-instance]')!.querySelector('[data-testid="officeview-search"]')
    expect([printed(denied), printed(search(denied))]).toEqual([false, false])
    expect(printed(allowed.querySelector('[data-testid="officeview-sheet-print-notice"]'))).toBe(true)
  })

  it('unmounting the print owner releases the document-wide exclusion', async () => {
    vi.spyOn(window, 'print').mockImplementation(() => {})
    const ui = render(<InteractiveSheetDoc doc={sheetDoc()} />)
    fireEvent.keyDown(ui.getByRole('region', { name: 'Spreadsheet viewer' }), { key: 'p', ctrlKey: true })
    await waitFor(() => expect(document.querySelectorAll('[data-officeview-sheet-print-owner]')).toHaveLength(1))
    ui.unmount()
    expect(document.querySelectorAll('[data-officeview-sheet-print-owner]')).toHaveLength(0)
  })
})

describe('search bar in a narrow viewer', () => {
  // jsdom has no layout: the geometry twin is tests/browser/ui-chrome-geometry.spec.ts.
  it('is bounded by the viewer width, lets the input shrink and wraps status/buttons', () => {
    const ui = render(<div style={{ position: 'relative', width: 240 }}><SearchBar inputRef={{ current: null }} query="x" onQuery={() => {}} count={3} active={0} indexing={false} onPrev={() => {}} onNext={() => {}} /></div>)
    const bar = ui.getByTestId('officeview-search')
    for (const cls of ['ov:max-w-[calc(100%-24px)]', 'ov:box-border', 'ov:flex-wrap']) expect(bar.classList.contains(cls), cls).toBe(true)
    expect(ui.getByRole('searchbox').classList.contains('ov:min-w-0')).toBe(true)
  })
  it('floating: the arrows are kit icon buttons and the input is the kit field (restyle stage 4)', () => {
    const ui = render(<SearchBar inputRef={{ current: null }} query="x" onQuery={() => {}} count={3} active={0} indexing={false} onPrev={() => {}} onNext={() => {}} />)
    for (const name of ['Previous match', 'Next match']) {
      const arrow = ui.getByRole('button', { name })
      for (const c of `${iconButtonCls} ov:shrink-0`.split(' ')) expect(arrow.classList.contains(c), `${name}: ${c}`).toBe(true)
    }
    const input = ui.getByRole('searchbox')
    for (const c of `${inputBaseCls} ov:w-37 ov:min-w-0 ov:shrink ov:basis-24 ov:grow ov:max-w-37`.split(' ')) expect(input.classList.contains(c), c).toBe(true)
    for (const c of ['ov:h-7', 'ov:text-[14px]', 'ov:outline-none', 'ov:focus-visible:border-accent']) expect(input.classList.contains(c), c).toBe(false)
    const bar = ui.getByTestId('officeview-search')
    for (const c of 'ov:rounded-panel ov:border ov:border-border ov:bg-surface ov:shadow-popover'.split(' ')) expect(bar.classList.contains(c), c).toBe(true)
  })
})

const LABELS = ['Search document', 'Previous match', 'Next match', 'Zoom in', 'Zoom out', 'Reset zoom']
const chrome = () => render(<div data-ov-theme-root="" data-ov-theme="light">
  <SearchBar inputRef={{ current: null }} query="x" onQuery={() => {}} count={3} active={0} indexing={false} onPrev={() => {}} onNext={() => {}} />
  <ZoomControls zoom={1} onIn={() => {}} onOut={() => {}} onReset={() => {}} atFit={false} />
</div>)

describe('touch targets (spec §513, AC-A11Y-02)', () => {
  // Computed sizes are asserted in tests/browser/ui-chrome-geometry.spec.ts.
  it('every labelled control carries the coarse 44px target classes; input keeps its 148px width class', () => {
    const ui = chrome()
    for (const name of LABELS) {
      const el = ui.getByLabelText(name)
      expect(el.classList.contains('ov:coarse:min-h-11'), name).toBe(true)
      expect(el.classList.contains('ov:coarse:min-w-11'), name).toBe(true)
    }
    expect(ui.getByRole('searchbox').classList.contains('ov:w-37')).toBe(true)
  })
})

describe('floating zoom controls on the kit (restyle stage 5)', () => {
  const SURFACE = ['ov:bg-surface', 'ov:border', 'ov:border-border', 'ov:rounded-control', 'ov:shadow-popover']
  it('the zoom pill is one surface holding kit ghost controls: 36 px square buttons around a 44 x 36 px readout with tabular digits', () => {
    const ui = render(<ZoomControls zoom={1.25} onIn={() => {}} onOut={() => {}} onReset={() => {}} atFit={false} />)
    const pill = ui.getByRole('group', { name: 'Zoom' })
    for (const c of [...SURFACE, 'ov:flex', 'ov:items-center', 'ov:absolute']) expect([...pill.classList], c).toContain(c)
    // out, readout, in: the same order as the paged zoom pill
    expect([...pill.querySelectorAll('button')].map(b => b.getAttribute('aria-label'))).toEqual(['Zoom out', 'Reset zoom', 'Zoom in'])
    const kitIcon = iconButtonCls.split(' ').filter(c => c !== 'ov:size-(--ov-control-height)')
    for (const name of ['Zoom in', 'Zoom out']) {
      const classes = [...ui.getByRole('button', { name }).classList]
      for (const c of [...kitIcon, 'ov:w-9', 'ov:h-9']) expect(classes, `${name} ${c}`).toContain(c)
      // the pill is the surface: a control inside it draws none of its own
      for (const c of ['ov:size-(--ov-control-height)', 'ov:bg-surface', 'ov:shadow-popover']) expect(classes, `${name} ${c}`).not.toContain(c)
    }
    const reset = ui.getByRole('button', { name: 'Reset zoom' })
    const replaced = ['ov:h-(--ov-control-height)', 'ov:px-2']
    const kitReadout = buttonCls('ghost', 'sm').split(' ').filter(c => !replaced.includes(c))
    for (const c of [...kitReadout, 'ov:tabular-nums', 'ov:w-11', 'ov:h-9', 'ov:px-0']) expect([...reset.classList], c).toContain(c)
    for (const c of replaced) expect([...reset.classList], c).not.toContain(c)
    expect(reset.textContent).toBe('125%')
  })
  it('a disabled Zoom out (at fit) has muted text and no hover fill (fix round 1)', () => {
    const ui = render(<ZoomControls zoom={1} onIn={() => {}} onOut={() => {}} onReset={() => {}} atFit />)
    const out = ui.getByRole('button', { name: 'Zoom out' }) as HTMLButtonElement
    expect(out.disabled).toBe(true)
    const classes = [...out.classList]
    expect(classes).toContain('ov:disabled:text-muted')
    expect(classes).toContain('ov:enabled:hover:bg-hover')
    expect(classes.filter(c => /^ov:hover:bg-/.test(c))).toEqual([])
    for (const el of ui.getByTestId('officeview-zoom-controls').querySelectorAll('button')) {
      expect(el.classList.contains('ov:font-[600]'), el.getAttribute('aria-label')!).toBe(false)
      expect(el.classList.contains('ov:focus-visible:outline-offset-1'), el.getAttribute('aria-label')!).toBe(false)
    }
  })
})

const TOOLBAR: PagedToolbarProps = {
  title: 'Report.docx', kind: 'document', current: 1, total: 3, onPrev() {}, onNext() {}, zoom: 1, onZoomIn() {}, onZoomOut() {},
  onResetZoom() {}, onFit() {}, fitActive: false, onCopy() {}, copyEnabled: true, copyState: 'idle', onPrint() {}, compact: false,
  showSearch: false, showZoom: true, focusSearchRequest: 0, onEscapeToDocument() {},
}

describe('control utility rule (spec §6.8)', () => {
  const COLOUR = /^ov:text-(text|muted|icon|accent|on-accent|on-dock|inherit)$/
  const BACKGROUND = /^ov:bg-/
  const PADDING = /^ov:p[xytrbl]?-/
  const BORDER = /^ov:border(-0)?$/
  it('every viewer control declares colour, background, padding and border utilities', () => {
    const ui = render(<div data-ov-theme-root="" data-ov-theme="light">
      <SearchBar inputRef={{ current: null }} query="x" onQuery={() => {}} count={0} active={0} indexing={false} onPrev={() => {}} onNext={() => {}} />
      <ZoomControls zoom={1} onIn={() => {}} onOut={() => {}} onReset={() => {}} atFit />
      {(['idle', 'done', 'failed'] as const).map(state => <PagedToolbar key={state} {...TOOLBAR} copyState={state} />)}
      <PagedToolbar {...TOOLBAR} compact />
    </div>)
    fireEvent.click(ui.getAllByLabelText('More options')[0])
    const controls = [...ui.container.querySelectorAll('[data-ov-theme-root] :is(button, input, select, textarea)')]
    // search (3) + zoom (3) + 3 desktop toolbars (prev, next, zoom out, reset, zoom in, fit, copy, print)
    // + compact toolbar (prev, next, zoom out, reset, zoom in, more) + its menu (fit, copy, print)
    expect(controls).toHaveLength(3 + 3 + 3 * 8 + 6 + 3)
    const missing = controls.flatMap(el => {
      const classes = [...el.classList]
      const label = el.getAttribute('aria-label') ?? el.getAttribute('data-testid') ?? el.tagName
      // padding on both axes: a lone ov:px-* lets a host rule such as
      // `.app button { padding: 20px }` set the block padding
      const padded = classes.some(c => /^ov:p-/.test(c)) || (classes.some(c => /^ov:px-/.test(c)) && classes.some(c => /^ov:py-/.test(c)))
      return ([['colour', COLOUR], ['background', BACKGROUND], ['padding', PADDING], ['border', BORDER]] as const)
        .filter(([what, re]) => what === 'padding' ? !padded : !classes.some(c => re.test(c))).map(([what]) => `${label}: ${what}`)
    })
    expect(missing).toEqual([])
  })
})

it('a denied paged print guard leaves an allowed page viewer and sheet viewer printable', async () => {
  const document = await docx()
  const a = render(<OfficeDoc document={document} allowPrint={false} />)
  const b = render(<OfficeDoc document={document} />)
  const c = render(<InteractiveSheetDoc doc={sheetDoc()} />)
  await waitFor(() => expect(a.container.querySelector('canvas')).toBeTruthy())
  await waitFor(() => expect(c.container.querySelector('[data-officeview-sheet-instance]')).toBeTruthy())
  expect(printed(a.container.querySelector('[data-officeview-root]'))).toBe(false)
  expect(printed(b.container.querySelector('[data-officeview-root]'))).toBe(true)
  expect(printed(c.container.querySelector('[data-officeview-sheet-print-notice]'))).toBe(true)
})
