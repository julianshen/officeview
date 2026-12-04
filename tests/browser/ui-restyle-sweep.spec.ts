/**
 * Viewer restyle Stage 5, Task 6: the screenshot sweep of the chrome surfaces S1–S22 and S27 (recon §12) at
 * 1280 x 800 (fine pointer) and 390 x 844 (touch, isMobile), light and dark, in Chromium with the real stylesheet.
 * The streamed surfaces (S23, S24) are legs of stream-ui-restyle.spec.ts and the presenter (S25, S26) of
 * slideshow-ui-restyle.spec.ts. Evidence only: every test is skipped unless `OV_S5_EVIDENCE=<dir>` is set, so CI never
 * runs it. Each capture writes `s5-<surface>-<state>-<width>-<theme>.png` there and appends one JSON line to
 * `sweep-log.jsonl`: the console errors and warnings since the previous capture, and two DOM scans that are leads for
 * a human look, not verdicts: text whose colour against its resolved ancestor background is under 4.5:1 (3:1 for
 * large text; canvas and paper are invisible to it, disabled controls are exempt), and text inputs or selects drawn
 * with no border.
 */
import { appendFileSync, mkdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { expect, test, type Locator, type Page } from '@playwright/test'
import { buildDocx, buildPptx } from '../../src/testdata/ooxml-builders'
import { xlsxBytes } from '../helpers/xlsx-package'
import { ensureFixtures, fixturePath, type FixtureName } from './viewer-e2e'

const DIR = process.env.OV_S5_EVIDENCE
test.skip(!DIR, 'evidence sweep: set OV_S5_EVIDENCE=<dir>')

type Theme = 'light' | 'dark'
const ROOT_TEXT: Record<Theme, string> = { light: 'rgb(9, 9, 11)', dark: 'rgb(250, 250, 250)' }
const PIVOTS = fileURLToPath(new URL('../fixtures/xlsx-pivots/', import.meta.url))

// ---- fixtures ------------------------------------------------------------------------------------------------------

const cell = (ref: string, value: string) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`
const LONG = 'A very long ledger note that keeps going '.repeat(6).slice(0, 200)
/** ui-restyle-filter.spec.ts's workbook: a Region column and a Note column with one 200-character value. */
const filterBytes = () => {
  const regions = ['North', 'South', 'East', 'West'], notes = ['short', LONG, 'brief', 'plain']
  return xlsxBytes({ sheetData: [`<row r="1">${cell('A1', 'Region')}${cell('B1', 'Note')}</row>`, ...Array.from({ length: 12 }, (_, i) => `<row r="${i + 2}">${cell(`A${i + 2}`, regions[i % 4]!)}${cell(`B${i + 2}`, notes[i % 4]!)}</row>`)].join('') })
}

/**
 * The GETPIVOTDATA seed with Formulas!D1 = an unmeasured GETPIVOTDATA shape (S3-T), as
 * tests/xlsx-viewer-pivot-dependents.test.tsx's stale-mark case builds it: once a pivot change commits, D1 keeps its
 * saved value and carries the stale corner mark (Ruling S3-AM).
 */
async function staleSeedBytes(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(readFileSync(join(PIVOTS, 'recipes/getpivotdata-seed.xlsx')))
  const path = 'xl/worksheets/sheet3.xml'
  let xml = await zip.file(path)!.async('string')
  const c = '<c r="D1"><f>GETPIVOTDATA(&quot;Sum of Sales&quot;,Pivot!$A$3,&quot;Channel&quot;,&quot;Web&quot;)</f><v>5</v></c>'
  const re = /(<row r="1"[^>]*>)([\s\S]*?)(<\/row>)/
  xml = re.test(xml) ? xml.replace(re, (_m, a: string, b: string, z: string) => `${a}${b}${c}${z}`) : xml.replace('</sheetData>', `<row r="1">${c}</row></sheetData>`)
  zip.file(path, xml.replace(/<dimension ref="[^"]*"\/>/, ''))
  return zip.generateAsync({ type: 'uint8array' })
}

const lines = (n: number) => Array.from({ length: n }, (_, i) => ({ runs: [{ text: `Line ${i + 1} of the paged toolbar test document, with enough words to wrap.` }] }))

const built = new Map<string, Promise<Uint8Array>>()
function bytesOf(name: string): Promise<Uint8Array> {
  if (!built.has(name)) {
    built.set(name, name === 'restyle-filter.xlsx' ? Promise.resolve(filterBytes())
      : name === 'stale-seed.xlsx' ? staleSeedBytes()
        : name === 'Report.docx' ? buildDocx(lines(220))
          : name === 'Deck.pptx' ? buildPptx([{ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: 'Slide text for the restyle test' }] }] }])
            : name.startsWith('pivots/') ? Promise.resolve(new Uint8Array(readFileSync(join(PIVOTS, name.slice('pivots/'.length)))))
              : Promise.resolve(new Uint8Array(readFileSync(fixturePath(name as FixtureName)))))
  }
  return built.get(name)!
}

// ---- the sweep context ---------------------------------------------------------------------------------------------

interface Sweep {
  page: Page
  width: number
  theme: Theme
  touch: boolean
  /** Opens /src/debug/viewer-e2e.html on a routed fixture, in this theme. */
  open(name: string, query?: Record<string, string>, wait?: 'grid' | 'paged' | 'none'): Promise<void>
  /** A full-viewport capture; `crop` also writes a padded crop of the element. */
  shot(surface: string, state: string, crop?: Locator, opts?: { themed?: boolean; note?: string }): Promise<void>
  /** Allows console errors matching `allow` until reset with null. */
  allow: ((text: string, url: string) => boolean) | null
}

const coarse = (page: Page) => page.evaluate(() => matchMedia('(pointer: coarse)').matches)
const settled = (page: Page) => page.waitForFunction(() => document.getAnimations().every(a => a.playState !== 'running'))
const visible = async (l: Locator) => (await l.count()) > 0 && await l.first().isVisible()

function sweep(page: Page, width: number, theme: Theme, touch: boolean): Sweep {
  const errors: string[] = [], warnings: string[] = [], allowed: string[] = []
  const s: Sweep = {
    page, width, theme, touch, allow: null,
    async open(name, query = {}, wait = 'grid') {
      await page.unrouteAll({ behavior: 'ignoreErrors' })
      await page.route(url => url.pathname.startsWith('/__fixtures/'), async route => {
        const requested = decodeURIComponent(new URL(route.request().url()).pathname.slice('/__fixtures/'.length))
        await route.fulfill({ body: Buffer.from(await bytesOf(requested)), contentType: 'application/octet-stream' })
      })
      await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: `/__fixtures/${name}`, theme, ...query })}`)
      if (wait === 'grid') await expect(page.getByRole('grid')).toBeVisible({ timeout: 90_000 })
      if (wait === 'paged') {
        await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
        await page.getByRole('toolbar', { name: 'Document toolbar' }).waitFor()
      }
      await page.evaluate(() => document.fonts.ready)
    },
    async shot(surface, state, crop, opts = {}) {
      await settled(page)
      if (opts.themed !== false) await expect(page.locator('[data-ov-theme-root]').first()).toHaveCSS('color', ROOT_TEXT[theme])
      const base = `s5-${surface}-${state}-${width}-${theme}`
      await page.screenshot({ path: join(DIR!, `${base}.png`) })
      const files = [`${base}.png`]
      if (crop) {
        const box = await crop.boundingBox()
        if (box) {
          const vp = page.viewportSize()!
          const x = Math.max(0, box.x - 12), y = Math.max(0, box.y - 12)
          const clip = { x, y, width: Math.min(vp.width, box.x + box.width + 12) - x, height: Math.min(vp.height, box.y + box.height + 12) - y }
          if (clip.width > 0 && clip.height > 0) {
            await page.screenshot({ path: join(DIR!, `${base}-crop.png`), clip })
            files.push(`${base}-crop.png`)
          }
        }
      }
      const scan = await page.evaluate(SCAN)
      appendFileSync(join(DIR!, 'sweep-log.jsonl'), `${JSON.stringify({ files, test: test.info().title, errors: errors.splice(0), allowedErrors: allowed.splice(0), warnings: warnings.splice(0), ...scan, ...(opts.note ? { note: opts.note } : {}) })}\n`)
    },
  }
  page.on('pageerror', e => errors.push(`pageerror: ${e.message}`))
  page.on('console', m => {
    const where = m.location().url
    if (m.type() === 'error') (s.allow?.(m.text(), where) ? allowed : errors).push(`${m.text()} (${where})`)
    if (m.type() === 'warning') warnings.push(m.text())
  })
  return s
}

/** The DOM scans (run in the page): low-contrast text runs and borderless text inputs and selects. */
const SCAN = () => {
  const parse = (c: string): number[] | null => {
    const m = /rgba?\(([^)]+)\)/.exec(c)
    if (!m) return null
    const p = m[1]!.split(/[\s,/]+/).filter(Boolean).map(Number)
    return [p[0]!, p[1]!, p[2]!, p[3] ?? 1]
  }
  const lum = (c: number[]) => {
    const [r, g, b] = c.slice(0, 3).map(v => v / 255).map(v => (v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)) as [number, number, number]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b
  }
  const over = (top: number[], under: number[]) => [0, 1, 2].map(i => top[i]! * top[3]! + under[i]! * (1 - top[3]!)).concat(1)
  const background = (el: Element): number[] | null => {
    const layers: number[][] = []
    for (let n: Element | null = el; n; n = n.parentElement) {
      const c = parse(getComputedStyle(n).backgroundColor)
      if (c && c[3]! > 0) { layers.push(c); if (c[3]! >= 1) break }
    }
    const last = layers.at(-1)
    if (!last || last[3]! < 1) return null
    return layers.reverse().reduce((acc, layer) => over(layer, acc))
  }
  const shown = (el: Element) => {
    const r = el.getBoundingClientRect()
    if (r.width < 2 || r.height < 2 || r.bottom < 0 || r.right < 0 || r.top > innerHeight || r.left > innerWidth) return false
    let opacity = 1
    for (let n: Element | null = el; n; n = n.parentElement) {
      const s = getComputedStyle(n)
      if (s.visibility === 'hidden' || s.display === 'none') return false
      opacity *= Number(s.opacity)
    }
    return opacity >= 0.5
  }
  const lowContrast = new Map<string, unknown>()
  for (const el of document.querySelectorAll('body *')) {
    const own = [...el.childNodes].filter(n => n.nodeType === Node.TEXT_NODE).map(n => n.textContent ?? '').join('').trim()
    if (!own || !shown(el) || el.closest('[disabled], [aria-disabled="true"], canvas, svg, script, style')) continue
    const s = getComputedStyle(el)
    const fg = parse(s.color)
    if (!fg || fg[3] === 0) continue
    const bg = background(el)
    if (!bg) continue
    const shownFg = fg[3]! < 1 ? over(fg, bg) : fg
    const [a, b] = [lum(shownFg), lum(bg)]
    const ratio = (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05)
    const size = parseFloat(s.fontSize), large = size >= 24 || (size >= 18.66 && Number(s.fontWeight) >= 700)
    if (ratio < (large ? 3 : 4.5)) {
      const key = `${own.slice(0, 40)}|${s.color}|${bg.join(',')}`
      lowContrast.set(key, { text: own.slice(0, 60), tag: el.tagName.toLowerCase(), ui: el.closest('[data-officeview-ui]')?.getAttribute('data-officeview-ui') ?? null, color: s.color, background: `rgb(${bg.slice(0, 3).map(Math.round).join(', ')})`, ratio: Math.round(ratio * 100) / 100, fontSize: s.fontSize })
    }
  }
  const borderless: unknown[] = []
  for (const el of document.querySelectorAll('input:not([type=checkbox]):not([type=radio]):not([type=hidden]), select, textarea')) {
    if (!shown(el) || el.closest('[aria-hidden="true"]')) continue
    const s = getComputedStyle(el)
    if (['Top', 'Right', 'Bottom', 'Left'].every(side => parseFloat(s.getPropertyValue(`border-${side.toLowerCase()}-width`)) === 0)) borderless.push({ tag: el.tagName.toLowerCase(), label: el.getAttribute('aria-label'), ui: el.closest('[data-officeview-ui]')?.getAttribute('data-officeview-ui') ?? null })
  }
  return { lowContrast: [...lowContrast.values()], borderless }
}

/** Clicks or taps by the context's pointer. */
const press = (s: Sweep, l: Locator) => (s.touch ? l.tap() : l.click())

/** A column header's action, behind the touch disclosure when the column is too narrow to show it inline. */
async function headerAction(s: Sweep, name: string, letter: string): Promise<Locator> {
  const action = s.page.getByRole('button', { name, exact: true })
  if (!(await visible(action))) {
    const disclosure = s.page.getByRole('button', { name: `Actions for column ${letter}`, exact: true })
    if (await visible(disclosure)) await press(s, disclosure)
  }
  await expect(action).toBeVisible()
  return action
}

/** The pivot field list, from the toolbar's Pivot fields button. */
async function fieldList(s: Sweep): Promise<Locator> {
  await press(s, s.page.getByRole('button', { name: 'Pivot fields' }))
  const list = s.page.locator('[data-officeview-ui=pivot-field-list]')
  await expect(list).toBeVisible()
  await expect(list.getByRole('checkbox').first()).toBeVisible()
  return list
}

// ---- the sweep -----------------------------------------------------------------------------------------------------

test.beforeAll(async () => {
  if (!DIR) return
  mkdirSync(DIR, { recursive: true })
  await ensureFixtures()
})

for (const theme of ['light', 'dark'] as const) {
  for (const vp of [{ width: 1280, height: 800, touch: false }, { width: 390, height: 844, touch: true }]) {
    test.describe(`sweep ${vp.width} ${theme}`, () => {
      test.use({ viewport: { width: vp.width, height: vp.height }, hasTouch: vp.touch, isMobile: vp.touch, colorScheme: theme, reducedMotion: 'reduce' })
      test.describe.configure({ timeout: 360_000 })
      const make = (page: Page) => sweep(page, vp.width, theme, vp.touch)

      test(`${vp.width} ${theme}: S1–S5 the sheet toolbar, More, the name box alert, tabs, the status line`, async ({ page }) => {
        const s = make(page)
        await s.open('f2-1k.xlsx')
        expect(await coarse(page)).toBe(vp.touch)
        const bar = page.locator('[data-officeview-ui=sheet-toolbar]')
        await s.shot('s01', 'toolbar', bar)
        // The notice line: copy off, so the sheet says selection copy is unavailable.
        await s.open('f2-1k.xlsx', { copy: '0' })
        await s.shot('s01', 'toolbar-copy-off', bar)
        await s.open('f2-1k.xlsx')
        await press(s, page.getByRole('button', { name: 'More sheet actions' }))
        const more = page.getByRole('menu').first()
        await expect(more).toBeVisible()
        await s.shot('s02', 'more-menu', more)
        await page.keyboard.press('Escape')
        await expect(more).toHaveCount(0)
        const box = page.getByRole('textbox', { name: 'Go To cell' })
        await box.fill('ZZZZZ1')
        await box.press('Enter')
        const alert = page.locator('[data-officeview-ui=sheet-toolbar] [role=alert], [role=alert]').first()
        await expect(alert).toBeVisible()
        await s.shot('s03', 'name-box-alert', bar)
        await s.shot('s05', 'status-line', page.locator('[data-officeview-ui=status-slot]'))

        await s.open('f7-three-sheets.xlsx')
        await s.shot('s04', 'tabs-three', page.locator('[data-officeview-ui=sheet-tabs]'))
        await s.open('f7-forty-sheets.xlsx')
        await s.shot('s04', 'tabs-forty-overflow', page.locator('[data-officeview-ui=sheet-tabs]'))

        await s.open('f2-storage.xlsx', { worker: '1', wcaps: 'idb-quota' }, 'none')
        const line = page.locator('[data-officeview-ui=viewer-status]')
        await expect(line).toContainText('This sheet could not be fully loaded', { timeout: 90_000 })
        await s.shot('s05', 'idb-quota-error', line)
      })

      test(`${vp.width} ${theme}: S6–S7 the header cluster and the touch lane`, async ({ page }) => {
        const s = make(page)
        await s.open('f2-1k.xlsx')
        const headers = page.locator('[data-officeview-ui=grid-headers]')
        // The grid's own focus ring (ruling S5-C1), drawn by keyboard focus.
        const grid = page.getByRole('grid')
        for (let i = 0; i < 40 && !(await grid.evaluate(el => el === document.activeElement)); i++) await page.keyboard.press('Tab')
        await expect(grid).toBeFocused()
        await s.shot('s06', 'grid-focus-ring', page.getByTestId('officeview-sheet-pane'))
        if (!vp.touch) {
          await page.locator('[role=columnheader][aria-label^="Column B"]').first().hover()
          await s.shot('s06', 'header-hover', page.locator('[role=columnheader][aria-label^="Column B"]').first())
          const cycle = page.getByRole('button', { name: 'Cycle sort column A' })
          await cycle.click()
          await expect(cycle).toHaveAttribute('aria-pressed', 'true', { timeout: 30_000 })
          await page.mouse.move(640, 600)
          await s.shot('s06', 'header-applied', page.locator('[role=columnheader][aria-label^="Column A"]').first())
          // Keyboard focus back on a header action: the sort dialog's Escape returns it there, focus-visible.
          const moreB = page.getByRole('button', { name: 'More sort options for B' })
          await page.getByRole('columnheader', { name: /^Column B/ }).hover()
          await moreB.click()
          await expect(page.getByRole('dialog', { name: 'Sort worksheet' })).toBeVisible()
          await page.keyboard.press('Escape')
          await expect(moreB).toBeFocused()
          await page.mouse.move(640, 600)
          await s.shot('s06', 'header-focus-ring', page.locator('[role=columnheader][aria-label^="Column B"]').first())
        } else {
          await s.shot('s06', 'header-quiet', headers)
        }
        if (!vp.touch) {
          // Zoomed out: 67 % (pointer away, then on column B), then compact at 50 %.
          const out = page.getByRole('button', { name: 'Zoom out' })
          const readout = page.getByRole('button', { name: 'Reset zoom' })
          for (let i = 0; i < 6 && (await readout.textContent()) !== '67%' && await out.isEnabled(); i++) await out.click()
          await expect(readout).toHaveText('67%')
          await page.mouse.move(640, 600)
          await s.shot('s06', 'header-67pct', headers)
          await page.locator('[role=columnheader][aria-label^="Column B"]').first().hover()
          await s.shot('s06', 'header-67pct-hover-b', headers)
          for (let i = 0; i < 6 && (await readout.textContent()) !== '50%' && await out.isEnabled(); i++) await out.click()
          await expect(readout).toHaveText('50%')
          await page.mouse.move(640, 600)
          await s.shot('s06', 'header-compact-zoomed-out', headers)
        } else {
          const disclosure = page.getByRole('button', { name: /^Actions for column / }).first()
          if (await visible(disclosure)) {
            await disclosure.tap()
            await s.shot('s07', 'touch-lane', headers)
          } else await s.shot('s07', 'touch-headers', headers, { note: 'no narrow column shows a disclosure at this zoom' })
        }
      })

      test(`${vp.width} ${theme}: S8–S11 filter, sort, resize guide, floating zoom`, async ({ page }) => {
        const s = make(page)
        await s.open('restyle-filter.xlsx')
        const menu = page.locator('[data-officeview-ui=filter-dropdown]')
        await openFilterFor(s, 'A')
        await s.shot('s08', vp.touch ? 'filter-sheet-scrim' : 'filter-dropdown', menu)
        await menu.getByLabel('Filter method').selectOption('custom')
        await s.shot('s08', 'filter-condition-editor', menu)
        await menu.getByRole('button', { name: 'Cancel', exact: true }).click()
        await expect(menu).toHaveCount(0)
        await openFilterFor(s, 'B')
        const row = menu.locator('label[data-value-ordinal]').filter({ has: page.getByRole('checkbox', { name: LONG, exact: true }) })
        const ordinal = Number(await row.getAttribute('data-value-ordinal'))
        await press(s, menu.getByRole('button', { name: `Inspect value ${ordinal + 1}`, exact: true }))
        const inspected = menu.locator('pre')
        await expect(inspected).toContainText(LONG)
        await inspected.scrollIntoViewIfNeeded()
        await s.shot('s08', 'filter-inspect', menu)
        await page.keyboard.press('Escape')

        await s.open('f2-1k.xlsx')
        await press(s, await headerAction(s, 'More sort options for B', 'B'))
        const dialog = page.getByRole('dialog', { name: 'Sort worksheet' })
        await expect(dialog).toBeVisible()
        await s.shot('s09', 'sort-dialog', dialog)
        await page.keyboard.press('Escape')
        await expect(dialog).toHaveCount(0)

        if (!vp.touch) {
          const edge = (await page.locator('[data-resize-column="1"]').first().boundingBox())!
          await page.mouse.move(edge.x + edge.width / 2, edge.y + edge.height / 2)
          await page.mouse.down()
          await page.mouse.move(edge.x + edge.width / 2 + 40, edge.y + edge.height / 2, { steps: 4 })
          const guide = page.locator('[data-officeview-ui="resize-guide"]')
          await expect(guide).toBeVisible()
          await s.shot('s10', 'resize-guide-chip', guide.locator('span').first())
          await page.keyboard.press('Escape')
          await page.mouse.up()

          const out = page.getByRole('button', { name: 'Zoom out' })
          const zoom = out.locator('xpath=..')
          await page.mouse.move(640, 400)
          await s.shot('s11', 'floating-zoom', zoom)
          for (let i = 0; i < 12 && await out.isEnabled(); i++) await out.click()
          await expect(out).toBeDisabled()
          await page.mouse.move(640, 400)
          await s.shot('s11', 'floating-zoom-out-disabled', zoom)
          await out.hover({ force: true })
          await s.shot('s11', 'floating-zoom-out-disabled-hover', zoom)
        }
      })

      test(`${vp.width} ${theme}: S12–S18 pivots`, async ({ page }) => {
        const s = make(page)
        // S12: a pivot change leaves Formulas!D1 stale.
        await s.open('stale-seed.xlsx')
        await press(s, page.getByRole('button', { name: 'Filter and sort Region' }))
        const region = page.getByRole('dialog', { name: 'Region' })
        await expect(region).toBeVisible()
        await region.getByRole('checkbox', { name: 'West' }).click()
        await region.getByRole('button', { name: 'OK', exact: true }).click()
        await expect(page.getByRole('button', { name: /West \(Region\)/ })).toHaveCount(0, { timeout: 30_000 })
        await press(s, page.getByRole('tab', { name: 'Formulas' }))
        const mark = page.locator('[data-officeview-ui="stale-mark"]').first()
        await expect(mark).toBeAttached({ timeout: 30_000 })
        await s.shot('s12', 'stale-mark', mark)

        await s.open('pivots/pivot-layout-compact.xlsx')
        await press(s, page.getByRole('button', { name: /^Filter and sort / }).first())
        const fieldMenu = page.locator(vp.touch ? '[data-pivot-menu=bottom-sheet]' : '[data-pivot-menu]').first()
        await expect(fieldMenu).toBeVisible()
        await s.shot('s13', vp.touch ? 'field-menu-sheet-scrim' : 'field-menu-dropdown', fieldMenu)
        await page.keyboard.press('Escape')
        await expect(fieldMenu).toHaveCount(0)
        const list = await fieldList(s)
        await s.shot('s15', vp.touch ? 'field-list-sheet' : 'field-list-docked', list)
        const opener = list.locator('select').filter({ has: page.locator('option[value="valueSettings"]') }).first()
        await opener.selectOption('valueSettings')
        const vfs = page.getByRole('dialog', { name: 'Value Field Settings' })
        await expect(vfs).toBeVisible()
        await s.shot('s16', 'value-field-settings', vfs)
        await page.keyboard.press('Escape')

        await s.open('pivots/pivot-page-field.xlsx')
        await press(s, page.getByRole('button', { name: /^Report filter/ }).first())
        const pageMenu = page.locator(vp.touch ? '[data-pivot-menu=bottom-sheet]' : '[data-pivot-menu]').first()
        await expect(pageMenu).toBeVisible()
        await s.shot('s14', vp.touch ? 'page-menu-sheet-scrim' : 'page-menu-dropdown', pageMenu)
        await page.keyboard.press('Escape')

        await s.open('pivots/interaction/s4-group-date-single-months.xlsx')
        const glist = await fieldList(s)
        await glist.locator('select').filter({ has: page.locator('option[value="group"]') }).first().selectOption('group')
        const group = page.locator('[data-officeview-ui=pivot-group-dialog]')
        await expect(group).toBeVisible()
        await s.shot('s17', 'group-dialog', group.locator('section'))
        await page.keyboard.press('Escape')

        await s.open('pivots/slicer-light1.xlsx')
        const slicer = page.locator('[data-officeview-ui=slicer-layer]')
        await expect(slicer).toBeAttached({ timeout: 30_000 })
        await s.shot('s18', 'slicer', slicer)
        await s.open('pivots/timeline-light1-months.xlsx')
        const timeline = page.locator('[data-officeview-ui=timeline-layer]')
        if (vp.touch) {
          // At 390 the timeline (anchored H8:L16) starts off-screen: go to its far corner.
          await page.getByRole('textbox', { name: 'Go To cell' }).fill('L16')
          await page.getByRole('textbox', { name: 'Go To cell' }).press('Enter')
        }
        await expect(timeline).toBeAttached({ timeout: 30_000 })
        await s.shot('s18', 'timeline', timeline)
      })

      test(`${vp.width} ${theme}: S19–S22 the paged toolbars, More, Present options, the print notice`, async ({ page }) => {
        const s = make(page)
        const toolbar = page.getByRole('toolbar', { name: 'Document toolbar' })
        const menu = (name: string) => page.getByRole('menu', { name })
        await s.open('Report.docx', { name: '1' }, 'paged')
        await s.shot('s19', vp.touch ? 'paged-compact-toolbar' : 'paged-toolbar', toolbar)
        await s.shot('s19', 'paged-status', page.getByTestId('officeview-status'))
        if (vp.touch) {
          await toolbar.getByLabel('More options').tap()
          await expect(menu('More options')).toBeVisible()
          await s.shot('s20', 'paged-more', menu('More options'))
          await page.keyboard.press('Escape')
        }
        // S22: the print chunk fails to load, so the viewer says the document could not be printed.
        const PRINT_CHUNK = '/src/components/paged/printDocument.ts'
        s.allow = (text, url) => text === 'Failed to load resource: net::ERR_FAILED' && new URL(url).pathname === PRINT_CHUNK
        await page.route(url => url.pathname === PRINT_CHUNK, route => route.abort())
        if (vp.touch) {
          await toolbar.getByLabel('More options').tap()
          await menu('More options').getByRole('menuitem', { name: 'Print' }).click()
        } else await toolbar.getByLabel('Print').click()
        const notice = page.locator('[data-ov-print-notice]')
        await expect(notice).toContainText('The document could not be printed. Please try again.')
        await s.shot('s22', 'print-notice', notice)
        s.allow = null

        await s.open('Deck.pptx', { name: '1' }, 'paged')
        await s.shot('s19', vp.touch ? 'paged-pptx-compact-toolbar' : 'paged-pptx-toolbar', toolbar)
        const opener = vp.touch ? 'More options' : 'Present options'
        await press(s, toolbar.getByLabel(opener))
        await expect(menu(opener).getByRole('menuitem', { name: 'Presenter View' })).toBeVisible()
        await s.shot('s21', 'present-options', menu(opener))
        await page.keyboard.press('Escape')
      })

      test(`${vp.width} ${theme}: S27 the host-isolation page`, async ({ page }) => {
        const s = make(page)
        await page.goto(`/src/debug/ui-host-isolation.html?host=last&theme=${theme}`)
        await page.locator('[data-viewer=sheet] [data-officeview-sheet-instance] canvas').first().waitFor()
        await page.locator('[data-viewer=paged] canvas').first().waitFor()
        // At 390 the paged viewer's Find is behind its More menu, so one search box shows.
        await expect(page.getByRole('searchbox')).toHaveCount(vp.touch ? 1 : 2)
        await s.shot('s27', 'host-isolation-hostile-last', undefined, { themed: false, note: 'two viewers on one host page; the root colour check is skipped' })
        // Positive control for the contrast scan: a #c8c8c8-on-white span is reported.
        await page.evaluate(() => {
          const span = document.createElement('span')
          span.id = 'scan-control'
          span.textContent = 'scan positive control'
          span.style.cssText = 'color:#c8c8c8;background:#fff;font-size:13px'
          document.body.append(span)
        })
        const control = await page.evaluate(SCAN)
        expect(control.lowContrast.some(x => (x as { text: string }).text === 'scan positive control')).toBe(true)
      })
    })
  }
}

/** Opens a column's filter menu (through the touch disclosure where needed) and waits for its value list. */
async function openFilterFor(s: Sweep, letter: string): Promise<void> {
  const filter = s.page.getByRole('button', { name: new RegExp(`^Filter column ${letter}`) })
  const disclosure = s.page.getByRole('button', { name: `Actions for column ${letter}`, exact: true })
  await expect(filter.or(disclosure).first()).toBeVisible()
  if (await filter.count() === 0) await press(s, disclosure)
  await press(s, filter.first())
  const menu = s.page.locator('[data-officeview-ui=filter-dropdown]')
  await expect(menu.getByRole('button', { name: 'OK', exact: true })).toBeEnabled()
}
