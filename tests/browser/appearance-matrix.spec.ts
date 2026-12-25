/**
 * Precision Paper §11 stage 1: the seven built-in accents in light and dark,
 * on the shipped <OfficeFile> (src/debug/viewer-e2e.html, `accent=` and
 * `theme=`; window.__viewerE2E.setAppearance changes them in place).
 *
 * For each document kind the run walks the 7 x 2 matrix on one mounted
 * viewer and asserts, against the first cell:
 *   - the theme root's attributes and resolved accent tokens;
 *   - paper pixels are identical (every page canvas, read back as bytes);
 *   - no layout shift: the root, the chrome and the paper keep their boxes;
 *   - the document is not reloaded (no second fixture request, same canvases).
 * With OV_APPEARANCE_SHOTS=<dir> it then writes one screenshot per cell, with
 * a Find open (and a cell selected on a sheet) so the accent shows.
 */
import { expect, test, type Page } from '@playwright/test'
import { mkdirSync } from 'node:fs'
import { join } from 'node:path'
import { buildDocx, buildPptx, buildXlsx } from '../../src/testdata/ooxml-builders'
import { ACCENTS, ACCENT_KEYS, type AccentKey } from '../../src/styles/tokens'

const SHOTS = process.env.OV_APPEARANCE_SHOTS
const MODES = ['light', 'dark'] as const

const fixtures: Record<string, () => Promise<Uint8Array>> = {
  'Report.docx': () => buildDocx(Array.from({ length: 40 }, (_, i) => ({ runs: [{ text: `Line ${i + 1} of the appearance matrix document, with enough words to wrap across the page.` }] }))),
  'Deck.pptx': () => buildPptx([{ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: 'Slide text for the appearance matrix' }] }] }]),
  'Book.xlsx': () => buildXlsx([{ name: 'Data', rows: Array.from({ length: 30 }, (_, r) => ({ r: r + 1, cells: ['A', 'B', 'C', 'D'].map((c, i) => ({ ref: `${c}${r + 1}`, v: (r + 1) * (i + 1) })) })) }]),
}

/** The paged toolbar or the sheet viewer's toolbar row. */
const CHROME = '[data-ov-theme-root] [role=toolbar], [data-ov-theme-root] [data-officeview-ui="sheet-toolbar"]'

const rgb = (hex: string) => { const n = parseInt(hex.slice(1), 16); return `rgb(${n >> 16}, ${n >> 8 & 255}, ${n & 255})` }

async function open(page: Page, name: string): Promise<{ requests: () => number }> {
  let requests = 0
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => {
    requests++
    await route.fulfill({ body: Buffer.from(await fixtures[name]()), contentType: 'application/octet-stream' })
  })
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: `/__fixtures/${name}`, name: '1', theme: 'light', accent: 'red' })}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  await page.locator(CHROME).first().waitFor()
  return { requests: () => requests }
}

/** Paper: every canvas but the sheet's UI overlay (selection, find), as a hash of its pixels, plus the boxes that must not move. */
const snapshot = (page: Page) => page.evaluate(async (chrome) => {
  const root = document.querySelector<HTMLElement>('[data-ov-theme-root]')!
  const box = (el: Element | null) => { if (!el) return null; const r = el.getBoundingClientRect(); return [r.x, r.y, r.width, r.height].map((v) => Math.round(v * 100) / 100) }
  const canvases = [...root.querySelectorAll<HTMLCanvasElement>('[data-officeview-root] canvas')].filter((c) => c.width > 0 && c.height > 0 && c.dataset.testid !== 'officeview-sheet-overlay')
  const paper: string[] = []
  for (const canvas of canvases) {
    const data = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data
    const digest = await crypto.subtle.digest('SHA-256', data)
    paper.push(`${canvas.width}x${canvas.height}:${[...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')}`)
  }
  const cs = getComputedStyle(root)
  return {
    paper,
    boxes: { root: box(root), region: box(root.querySelector('[data-officeview-root]')), toolbar: box(document.querySelector(chrome)), canvas: box(canvases[0] ?? null) },
    attrs: { theme: root.getAttribute('data-ov-theme'), accent: root.getAttribute('data-ov-accent') },
    tokens: Object.fromEntries(['--ov-accent', '--ov-accent-hover', '--ov-accent-signal', '--ov-accent-pale', '--ov-color-selection', '--ov-color-find-active', '--ov-color-surface', '--ov-color-backdrop'].map((name) => [name, cs.getPropertyValue(name).trim()])),
    ring: (() => { const probe = document.createElement('i'); probe.style.color = 'var(--ov-color-ring)'; root.appendChild(probe); const value = getComputedStyle(probe).color; probe.remove(); return value })(),
  }
}, CHROME)

for (const name of Object.keys(fixtures)) {
  test(`${name}: 7 accents x light/dark keep the paper, the layout and the loaded document`, async ({ page }) => {
    test.setTimeout(180_000)
    await page.setViewportSize({ width: 1280, height: 800 })
    const session = await open(page, name)
    // Tiles and pages settle before the reference is taken.
    await page.waitForTimeout(800)
    const reference = await snapshot(page)
    expect(reference.paper.length).toBeGreaterThan(0)
    if (SHOTS) mkdirSync(SHOTS, { recursive: true })
    for (const mode of MODES) {
      for (const accent of ACCENT_KEYS as readonly AccentKey[]) {
        await page.evaluate(([theme, key]) => window.__viewerE2E!.setAppearance({ theme: theme as 'light' | 'dark', accent: key as never }), [mode, accent])
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveAttribute('data-ov-accent', accent)
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveAttribute('data-ov-theme', mode)
        // Two frames: the canvas palette is re-read in an observer and overlays repaint.
        await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))))
        const now = await snapshot(page)
        const label = `${name} ${accent} ${mode}`
        expect(now.tokens['--ov-accent'], label).toBe(ACCENTS[accent].accent)
        expect(now.tokens['--ov-accent-hover'], label).toBe(ACCENTS[accent].hover)
        expect(now.tokens['--ov-accent-signal'], label).toBe(ACCENTS[accent].signal)
        expect(now.tokens['--ov-accent-pale'], label).toBe(ACCENTS[accent].pale)
        // Paper colours keep the accent tier in dark; the ring on the dark desk takes the signal tier.
        expect(now.tokens['--ov-color-selection'], label).toBe(ACCENTS[accent].accent)
        expect(now.tokens['--ov-color-find-active'], label).toBe(ACCENTS[accent].accent)
        expect(now.ring, label).toBe(rgb(mode === 'dark' ? ACCENTS[accent].signal : ACCENTS[accent].accent))
        expect(now.tokens['--ov-color-surface'], label).toBe(mode === 'dark' ? '#22282f' : '#ffffff')
        expect(now.tokens['--ov-color-backdrop'], label).toBe(mode === 'dark' ? '#2b333b' : accent === 'silver' ? '#eceef0' : '#f2f2f2')
        expect(now.paper, `${label}: paper pixels`).toEqual(reference.paper)
        expect(now.boxes, `${label}: layout`).toEqual(reference.boxes)
      }
    }
    expect(session.requests(), 'the document was fetched once').toBe(1)
    if (!SHOTS) return
    // The screenshots show the accent at work: a Find with matches (and a selected cell on a sheet).
    if (name.endsWith('.xlsx')) await page.getByRole('grid').click({ position: { x: 150, y: 120 } })
    await page.getByRole('searchbox', { name: 'Search document' }).fill(name.endsWith('.xlsx') ? '12' : name.endsWith('.pptx') ? 'matrix' : 'Line 1')
    await page.waitForTimeout(400)
    for (const mode of MODES) {
      for (const accent of ACCENT_KEYS as readonly AccentKey[]) {
        await page.evaluate(([theme, key]) => window.__viewerE2E!.setAppearance({ theme: theme as 'light' | 'dark', accent: key as never }), [mode, accent])
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveAttribute('data-ov-accent', accent)
        await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))))
        await page.screenshot({ path: join(SHOTS, `${name.split('.').pop()}-${accent}-${mode}.png`) })
      }
    }
  })
}

test('accent="custom" derives hover, signal and pale from customAccent, and ignores a malformed colour', async ({ page }) => {
  await open(page, 'Report.docx')
  await page.evaluate(() => window.__viewerE2E!.setAppearance({ theme: 'light', accent: 'custom', customAccent: '#7A3E9D' }))
  await expect(page.locator('[data-ov-theme-root]').first()).toHaveAttribute('data-ov-accent', 'custom')
  const resolved = await page.evaluate(() => {
    const root = document.querySelector<HTMLElement>('[data-ov-theme-root]')!
    const read = (name: string) => { const probe = document.createElement('i'); probe.style.color = `var(${name})`; root.appendChild(probe); const value = getComputedStyle(probe).color; probe.remove(); return value }
    return { accent: read('--ov-accent'), hover: read('--ov-accent-hover'), signal: read('--ov-accent-signal'), pale: read('--ov-accent-pale') }
  })
  expect(resolved.accent).toBe('rgb(122, 62, 157)')
  // color-mix results serialise as color(srgb ...): 12% darker, 22% lighter, 90% white.
  const channels = (value: string) => (value.match(/[\d.]+/g) ?? []).map(Number).slice(0, 3)
  const close = (got: string, want: number[]) => channels(got).forEach((v, i) => expect(Math.abs(v - want[i] / 255), `${got} vs ${want}`).toBeLessThan(0.006))
  close(resolved.hover, [122 * 0.88, 62 * 0.88, 157 * 0.88])
  close(resolved.signal, [122 * 0.78 + 255 * 0.22, 62 * 0.78 + 255 * 0.22, 157 * 0.78 + 255 * 0.22])
  close(resolved.pale, [122 * 0.1 + 255 * 0.9, 62 * 0.1 + 255 * 0.9, 157 * 0.1 + 255 * 0.9])
  await page.evaluate(() => window.__viewerE2E!.setAppearance({ theme: 'light', accent: 'custom', customAccent: 'purple' }))
  await expect.poll(() => page.evaluate(() => getComputedStyle(document.querySelector('[data-ov-theme-root]')!).getPropertyValue('--ov-accent').trim())).toBe('#b32a2a')
})
