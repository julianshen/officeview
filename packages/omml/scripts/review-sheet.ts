/**
 * Review sheet: each layout case drawn by this package (node-canvas, 48 px) next to Chromium's MathML Core rendering
 * of the same tree in the same font (the bundled STIX Two Math), with its linear text. Writes <outDir>/index.html and
 * <outDir>/sheet.png.
 *
 *   bun packages/omml/scripts/review-sheet.ts <outDir>
 *
 * Set OMML_CHROMIUM to a Chromium or headless-shell executable when Playwright's own build is not installed.
 */
import { createCanvas } from 'canvas'
import { mkdirSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { chromium } from '@playwright/test'
import { draw, layout, parse, toLinearText, type MathCanvas } from '../src/index'
import { LAYOUT_CASES } from '../tests/fixtures/layout-cases'
import { stix } from '../tests/helpers/layout'
import { toMathML } from '../tests/helpers/mathml'

const SIZE = 48, PAD = 8
const outDir = process.argv[2]
if (!outDir) {
  console.error('usage: bun packages/omml/scripts/review-sheet.ts <outDir>')
  process.exit(2)
}
mkdirSync(outDir, { recursive: true })
const fontUrl = new URL('../fonts/STIXTwoMath-Regular.otf', import.meta.url).href

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
const rows: string[] = []
for (const c of LAYOUT_CASES) {
  const tree = parse(c.omml)
  if ('refused' in tree) throw new Error(`${c.name}: parse refused ${tree.reason}`)
  const out = layout(tree, { font: stix(), fontSize: SIZE, display: c.display })
  if ('refused' in out) throw new Error(`${c.name}: layout refused ${out.reason} ${out.detail}`)
  const box = out.lines[0]
  const canvas = createCanvas(Math.ceil(box.width + 2 * PAD), Math.ceil(box.ascent + box.descent + 2 * PAD))
  const ctx = canvas.getContext('2d')
  ctx.fillStyle = '#fff'
  ctx.fillRect(0, 0, canvas.width, canvas.height)
  draw(ctx as unknown as MathCanvas, box, PAD, PAD + box.ascent)
  writeFileSync(join(outDir, `${c.name}.png`), canvas.toBuffer('image/png'))
  rows.push(`<tr><td class="name">${esc(c.name)}<br><code>${esc(toLinearText(tree))}</code>${c.display ? '<br><i>display</i>' : ''}</td>` +
    `<td><img src="${esc(c.name)}.png" width="${canvas.width}" height="${canvas.height}"></td>` +
    `<td class="mml">${toMathML(tree, c.display ?? false)}</td></tr>`)
}

const html = `<!doctype html><meta charset="utf-8"><title>omml stage 2 review sheet</title>
<style>
@font-face { font-family: STIXLocal; src: url("${fontUrl}"); }
body { font: 14px system-ui, sans-serif; margin: 16px; background: #fff; color: #000; }
math { font-family: STIXLocal; font-size: ${SIZE}px; }
table { border-collapse: collapse; }
td, th { border: 1px solid #ccc; padding: 6px 12px; vertical-align: middle; }
td.name { width: 220px; } td.mml { padding: ${PAD}px; }
</style>
<h1>@officeview/omml stage 2: ours (left) vs Chromium MathML Core (right), STIX Two Math ${SIZE}px</h1>
<table><tr><th>case</th><th>@officeview/omml</th><th>Chromium MathML</th></tr>
${rows.join('\n')}
</table>`
const htmlPath = resolve(outDir, 'index.html')
writeFileSync(htmlPath, html)

const browser = await chromium.launch(process.env.OMML_CHROMIUM ? { executablePath: process.env.OMML_CHROMIUM } : {})
const page = await browser.newPage({ viewport: { width: 1100, height: 800 } })
await page.goto(`file://${htmlPath}`)
await page.evaluate(() => document.fonts.ready)
await page.screenshot({ path: join(outDir, 'sheet.png'), fullPage: true })
await browser.close()
console.log(`wrote ${htmlPath} and sheet.png (${LAYOUT_CASES.length} cases); script ${fileURLToPath(import.meta.url)}`)
