/** Every layout and paint of a file runs with that file's default Asian font, whichever job draws it. */
import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import ts from 'typescript'
import { afterAll, afterEach, beforeEach, describe, expect, it } from 'bun:test'
import { drawsCjk, serverBackend } from '../src/backend'
import { Pool } from '../src/pool'
import { DocumentHost, DRAWING_JOBS, layoutFingerprint, type MarkSpec } from '../src/render'
import { cjkDocx, cjkPptx, cjkXlsx } from './fixtures/cjk-files'
import { recordTextCalls } from './fixtures/text-calls'

const { calls, stop } = recordTextCalls()
afterAll(stop)

const saved = { LANG: process.env.LANG, LC_ALL: process.env.LC_ALL }
const setLang = (LANG: string) => { process.env.LANG = LANG; delete process.env.LC_ALL }
beforeEach(() => { setLang('en_US.UTF-8'); calls.length = 0 })
afterEach(() => { for (const k of ['LANG', 'LC_ALL'] as const) if (saved[k] === undefined) delete process.env[k]; else process.env[k] = saved[k] })

const mark = { kind: 'fixed' } as const, clock = { day: '2026-06-01', timeZone: 'UTC' }
const unit = { unitIndex: 0, scale: 1, mark } as const
const tile = { sheetIndex: 0, viewGen: 0, zoomStep: 3, dpr: 1, palette: 'light', col: 0, row: 0, mark, clock } as const
const showJob = { unitIndex: 0, scale: 1, motion: 'full', mark, strictMarks: false } as const
/** The languages of the calls that hold `ch`, by method. */
function langs(ch: string): { measured: string[]; painted: string[] } {
  const of = (measure: boolean) => [...new Set(calls.filter((c) => (c.method === 'measureText') === measure && c.text.includes(ch)).map((c) => c.lang))]
  return { measured: of(true), painted: of(false) }
}
const both = (lang: string) => ({ measured: [lang], painted: [lang] })
const calibri = (text: string) => [{ font: 'Calibri', text }]

describe('a file’s default font', () => {
  it('Word: layout, page, print text and commands', async () => {
    const host = new DocumentHost(), { docKey } = await host.open('w', await cjkDocx({ lines: calibri('直接'), defaultFont: 'MS Mincho' }), 'visible-only')
    expect(langs('直').measured).toEqual(['ja-JP'])
    calls.length = 0
    host.render(docKey, { ...unit, projection: 'final-raster' })
    expect(langs('直').painted).toEqual(['ja-JP'])
    calls.length = 0
    host.render(docKey, { ...unit, projection: 'commands' })
    expect(langs('直').measured).toEqual(['ja-JP'])
    calls.length = 0
    host.text(docKey, { op: 'prepare', unit: 0 })
    expect(langs('直').painted).toEqual(['ja-JP'])
    host.drop(docKey)
  })

  it('Excel: units, tiles and fit', async () => {
    const host = new DocumentHost(), bytes = await cjkXlsx({ lines: calibri('直接'), defaultFont: '新細明體' })
    const { docKey } = await host.open('x', bytes, 'visible-only', { sheetMode: 'tiles' })
    await host.renderTile(docKey, tile)
    expect(langs('直')).toEqual(both('zh-TW'))
    calls.length = 0
    await host.sheetText(docKey, clock, { op: 'fit', sheetIndex: 0, axis: 'col', index: 0, pane: { x: 0, y: 0, width: 640, height: 400 }, sizes: [] })
    expect(langs('直').measured).toEqual(['zh-TW'])
    calls.length = 0
    await host.ensurePaintables(docKey)
    host.render(docKey, { ...unit, projection: 'final-raster' })
    expect(langs('直').painted).toEqual(['zh-TW'])
    host.drop(docKey)
  })

  it('two files at work at the same time keep their own', async () => {
    const host = new DocumentHost()
    const [jx, tx] = await Promise.all([cjkXlsx({ lines: calibri('日'), defaultFont: 'Meiryo' }), cjkXlsx({ lines: calibri('月'), defaultFont: '新細明體' })])
    const [jw, tw] = await Promise.all([cjkDocx({ lines: calibri('火'), defaultFont: 'MS Mincho' }), cjkDocx({ lines: calibri('水'), defaultFont: '標楷體' })])
    const [a, b, c, d] = await Promise.all([host.open('jx', jx, 'visible-only', { sheetMode: 'tiles' }), host.open('tx', tx, 'visible-only', { sheetMode: 'tiles' }), host.open('jw', jw, 'visible-only'), host.open('tw', tw, 'visible-only')])
    const fit = { op: 'fit', sheetIndex: 0, axis: 'col', index: 0, pane: { x: 0, y: 0, width: 640, height: 400 }, sizes: [] } as const
    await Promise.all([0, 1, 2, 3, 4].flatMap(() => [host.renderTile(a.docKey, tile), host.renderTile(b.docKey, tile), host.sheetText(a.docKey, clock, { ...fit, sizes: [] }), host.sheetText(b.docKey, clock, { ...fit, sizes: [] })]))
    expect([langs('日'), langs('月')]).toEqual([both('ja-JP'), both('zh-TW')])
    expect([langs('火').measured, langs('水').measured]).toEqual([['ja-JP'], ['zh-TW']])
    for (const o of [a, b, c, d]) host.drop(o.docKey)
  })
})

it('PowerPoint: the run’s own Asian language, then the font; the same in a show', async () => {
  const host = new DocumentHost()
  const bytes = await cjkPptx({ lines: [{ font: 'MS Mincho', text: '日', lang: 'zh-TW' }, { font: 'MS Mincho', text: '月', lang: 'en-US' }] })
  const { docKey } = await host.open('p', bytes, 'visible-only')
  host.render(docKey, { ...unit, projection: 'final-raster' })
  expect([langs('日'), langs('月')]).toEqual([both('zh-TW'), both('ja-JP')])
  calls.length = 0
  const plan = await host.showPlan(docKey, showJob)
  expect('refused' in plan).toBe(false)
  expect([langs('日').painted, langs('月').painted]).toEqual([['zh-TW'], ['ja-JP']])
  expect(calls.filter((c) => c.text.includes('月') && c.method === 'fillText').every((c) => c.font.endsWith('"Noto Serif CJK JP"') || c.font.endsWith('Noto Serif CJK JP'))).toBe(true)
  host.drop(docKey)
})

it('PowerPoint: Asian text in a run of another language is measured and painted alike, the rest in its own', async () => {
  setLang('ko_KR.UTF-8')
  const host = new DocumentHost(), { docKey } = await host.open('de', await cjkPptx({ lines: [{ font: 'SimSun', text: '骨', lang: 'de-DE' }, { font: 'SimSun', text: 'Wort', lang: 'de-DE' }] }), 'visible-only')
  host.render(docKey, { ...unit, projection: 'final-raster' })
  expect([langs('骨'), langs('Wort')]).toEqual([both('zh-CN'), both('de-DE')])
  calls.length = 0
  expect('refused' in await host.showPlan(docKey, showJob)).toBe(false)
  expect([langs('骨'), langs('Wort')]).toEqual([both('zh-CN'), both('de-DE')])
  host.drop(docKey)
})

it('marks are drawn outside the file’s language', async () => {
  const host = new DocumentHost(), named = { kind: 'viewer', text: '山田 mark' } as const
  const word = await host.open('m', await cjkDocx({ lines: calibri('直接'), defaultFont: '新細明體' }), 'visible-only')
  host.render(word.docKey, { ...unit, mark: named, projection: 'final-raster' })
  const sheet = await host.open('s', await cjkXlsx({ lines: calibri('直接'), defaultFont: '新細明體' }), 'visible-only', { sheetMode: 'tiles' })
  await host.renderTile(sheet.docKey, { ...tile, mark: named })
  const marks = calls.filter((c) => /mark/i.test(c.text) || c.text.includes('山'))
  expect(marks.length).toBeGreaterThan(0)
  expect([...new Set(marks.map((c) => c.lang))]).toEqual(['en-US'])
  host.drop(word.docKey); host.drop(sheet.docKey)
})

describe('files without Asian text do not change', () => {
  const lines = calibri('English 12 ✓ ① ■ → ★')
  async function drawn(o: object) {
    calls.length = 0
    const host = new DocumentHost(), { docKey } = await host.open('e', await cjkDocx({ lines, ...o }), 'visible-only')
    const widths = calls.filter((c) => c.method === 'measureText').map((c) => [c.text, c.width])
    const png = host.render(docKey, { ...unit, projection: 'final-raster' }), commands = host.render(docKey, { ...unit, projection: 'commands' })
    host.drop(docKey)
    if (png.kind !== 'raster' || commands.kind !== 'commands') throw new Error('unexpected projection')
    return { widths, png: Buffer.from(png.png).toString('base64'), ops: Buffer.from(commands.ops).toString('base64') }
  }
  it.each([['a language setting', { themeLang: 'zh-CN' }], ['a default Asian font', { defaultFont: 'SimSun' }]] as const)('with %s', async (_n, o) => {
    const plain = await drawn({}), other = await drawn(o)
    expect(plain.widths.length).toBeGreaterThan(0)
    expect(other).toEqual(plain)
  })
})

it('a relaxed session gets an image of a page the font pack cannot draw', async () => {
  // Two servers, whatever this machine has: one with a glyph for each character, one with the same empty box for all.
  const real = serverBackend()
  const drawing = (glyph: (ch: string) => string) => ({ ...real, createCanvas: (w: number, h: number) => {
    const canvas = real.createCanvas(w, h), ctx = canvas.getContext('2d')!, fillText = ctx.fillText.bind(ctx)
    const view = new Proxy(ctx, {
      get: (t, k) => {
        if (k === 'fillText') return (text: string, x: number, y: number) => fillText(text.replace(/[^\x00-\xff]/g, glyph), x, y)
        const v: unknown = Reflect.get(t, k)
        return typeof v === 'function' ? v.bind(t) : v
      },
      set: (t, k, v) => Reflect.set(t, k, v),
    })
    canvas.getContext = (() => view) as never
    return canvas
  } })
  const glyphs = drawing((ch) => String.fromCharCode(65 + ch.charCodeAt(0) % 25)), boxes = drawing(() => 'O')
  const noKorean = drawing((ch) => /\p{sc=Hangul}/u.test(ch) ? 'O' : String.fromCharCode(65 + ch.charCodeAt(0) % 25))
  const drawn = (backend: typeof real) => ['直接', 'テスト', '한국어', '직접 直接', 'Direct'].map((text) => drawsCjk(backend, text))
  expect(drawn(glyphs)).toEqual([true, true, true, true, true])
  expect(drawn(boxes)).toEqual([false, false, false, false, true])
  expect(drawn(noKorean)).toEqual([true, true, false, false, true])
  const sent = async (text: string, host = new DocumentHost(glyphs), by: MarkSpec = mark) => {
    const { docKey } = await host.open(text, await cjkDocx({ lines: calibri(text) }), 'visible-only')
    const r = host.render(docKey, { ...unit, mark: by, projection: 'commands' })
    host.drop(docKey)
    return r.kind === 'raster' ? [r.kind, r.fallback] : [r.kind]
  }
  expect(await sent('直接')).toEqual(['raster', 'face-missing'])
  expect(await sent('Direct')).toEqual(['commands'])
  // A viewer's name in the mark does not decide for the page.
  const viewer = { kind: 'viewer', text: '山田' } as const
  expect(await sent('Direct', undefined, viewer)).toEqual(['commands'])
  expect(await sent('直接', undefined, viewer)).toEqual(['raster', 'face-missing'])
  expect(await sent('直接', new DocumentHost(boxes))).toEqual(['commands'])
  expect(await sent('直接', new DocumentHost(noKorean))).toEqual(['raster', 'face-missing'])
  expect(await sent('한국어', new DocumentHost(noKorean))).toEqual(['commands'])
})

describe('the layout fingerprint', () => {
  const at = (LANG: string) => { setLang(LANG); return layoutFingerprint('visible-only@1') }
  it('follows the server language; English and none are the same', () => {
    expect(new Set(['ja_JP.UTF-8', 'ko_KR.UTF-8', 'sr_RS.UTF-8', 'en_GB.UTF-8'].map(at)).size).toBe(4)
    expect(at('en_US.UTF-8')).toBe(at('C'))
  })
  it('is the same on a render worker', async () => {
    const main = at('ja_JP.UTF-8'), pool = new Pool({ workers: 1 })
    try { expect((await pool.open('f', await cjkDocx({ lines: calibri('直') }), 'visible-only')).layoutFingerprint).toBe(main) } finally { await pool.dispose() }
  }, 60_000)
})

it('every public method of the host either draws in its file’s scope or is listed here as drawing nothing', () => {
  // `open` and `ensurePaintables` enter the scope themselves.
  const others = ['constructor', 'configure', 'open', 'ensurePaintables', 'releaseView', 'retainedViewsForTests', 'has', 'drop', 'docCount', 'configureMedia', 'mediaTable', 'mediaProbes', 'mediaRefs', 'mediaPart', 'showCacheStats', 'servedUnit', 'servedBytes', 'setServedCacheBytes']
  const source = ts.createSourceFile('render.ts', readFileSync(new URL('../src/render.ts', import.meta.url), 'utf8'), ts.ScriptTarget.Latest)
  const host = source.statements.find((s): s is ts.ClassDeclaration => ts.isClassDeclaration(s) && s.name?.text === 'DocumentHost')!
  const hidden = (m: ts.ClassElement) => ts.canHaveModifiers(m) && !!ts.getModifiers(m)?.some((k) => k.kind === ts.SyntaxKind.PrivateKeyword)
  const methods = host.members.filter((m) => !hidden(m) && (ts.isMethodDeclaration(m) || ts.isAccessor(m) || ts.isConstructorDeclaration(m)))
  const names = methods.map((m) => ts.isConstructorDeclaration(m) ? 'constructor' : (m.name as ts.Identifier).text)
  expect([...new Set(names)].sort()).toEqual([...DRAWING_JOBS, ...others].sort())
})

describe('speaker notes', () => {
  const run = (text: string, lang?: string) => `<a:r><a:rPr${lang ? ` lang="${lang}"` : ''}/><a:t>${text}</a:t></a:r>`
  async function noted(runs: string): Promise<Uint8Array> {
    const z = await JSZip.loadAsync(await cjkPptx({ lines: [] })), rels = 'ppt/slides/_rels/slide1.xml.rels'
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    z.file(rels, (await z.file(rels)!.async('string')).replace('</Relationships>', `<Relationship Id="rNotes" Type="${R}/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>`))
    z.file('ppt/notesSlides/notesSlide1.xml', `<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="N"/><p:cNvSpPr/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p>${runs}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`)
    z.file('[Content_Types].xml', (await z.file('[Content_Types].xml')!.async('string')).replace('</Types>', '<Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/></Types>'))
    return z.generateAsync({ type: 'uint8array' })
  }
  it.each([
    ['their own language', run('直接', 'zh-TW'), 'zh-TW'],
    ['the language of most of their Asian text', run('A long English opening', 'ko-KR') + run('直', 'zh-CN') + run('直接直接', 'ja-JP'), 'ja-JP'],
    ['the language of most Asian characters, not of the longest run', run('A long sentence in English (直)', 'zh-CN') + run('直接', 'ja-JP'), 'ja-JP'],
    ['the language of a field too', run('直', 'zh-CN') + run('直接', 'ja-JP').replaceAll('a:r>', 'a:fld>'), 'ja-JP'],
    ['the language of the part that is shown', run('直'.repeat(300), 'ja-JP') + run('a'.repeat(65_300), 'en-US') + run('直'.repeat(900), 'zh-CN'), 'ja-JP'],
    ['the server’s, when they name none', run('直接', 'en-US'), 'ko-KR'],
  ])('are measured and drawn in %s, and the mark is not', async (_n, runs, lang) => {
    setLang('ko_KR.UTF-8')
    const host = new DocumentHost(), { docKey } = await host.open('n', await noted(runs), 'full')
    calls.length = 0
    await host.notes(docKey, { unitIndex: 0, scale: 1, draw: true, mark: { kind: 'viewer', text: '山田' } })
    expect(langs('直')).toEqual(both(lang))
    expect(langs('山').painted).toEqual(['ko-KR'])
    host.drop(docKey)
  })
})
