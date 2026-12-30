/** Setting a font on a pinned context also adds the Noto family and sets the canvas language. */
import { createCanvas } from '@napi-rs/canvas'
import { afterEach, beforeEach, describe, expect, it } from 'bun:test'
import { pinCanvas } from '../src/backend'
import { inDocument } from '../src/cjk-document'
import { loadPack, pinFonts, pinFontString } from '../src/fonts'

type Ctx = { font: string; lang: string; save(): void; restore(): void; reset(): void; measureText(text: string): unknown }
const pack = loadPack()
const saved = { LANG: process.env.LANG, LC_ALL: process.env.LC_ALL }
function setLang(LANG: string) { process.env.LANG = LANG; delete process.env.LC_ALL }
beforeEach(() => setLang('en_US.UTF-8'))
afterEach(() => { for (const k of ['LANG', 'LC_ALL'] as const) if (saved[k] === undefined) delete process.env[k]; else process.env[k] = saved[k] })

/** A pinned context, the native one under it, and their canvas. */
function make(pin: { packOnly?: boolean } = {}) {
  const canvas = createCanvas(50, 50), native = canvas.getContext('2d') as unknown as Ctx
  pinCanvas(canvas as never, pack, pin)
  return { canvas, native, x: canvas.getContext('2d') as unknown as Ctx }
}

describe('the font string', () => {
  it('adds the Noto family last, once', () => {
    expect(pinFontString('12pt "SimSun", sans-serif', pack)).toBe('12pt "SimSun", sans-serif, "Noto Serif CJK JP"')
    expect(pinFontString('12pt "Meiryo"', pack)).toBe('12pt "Meiryo", "Liberation Serif", "Noto Sans CJK JP"')
    // Named alone it falls to Liberation Serif, whose Latin letters must stay ahead of Noto's.
    expect(pinFontString('12pt "SimSun"', pack)).toBe('12pt "SimSun", "Liberation Serif", "Noto Serif CJK JP"')
    expect(pinFontString(pinFontString('12pt "SimSun"', pack), pack)).toBe('12pt "SimSun", "Liberation Serif", "Noto Serif CJK JP"')
    const once = pinFontString('12pt "SimSun", Calibri', pack)
    expect(once).toBe('12pt "SimSun", "Carlito", "Noto Serif CJK JP"')
    expect(pinFontString(once, pack)).toBe(once)
  })
  it('the first family decides', () => {
    expect(pinFontString('12pt Calibri, SimSun', pack)).toBe('12pt "Carlito", SimSun')
  })
  it('keeps the Noto family in a slideshow', () => {
    expect(pinFontString('12pt "PMingLiU", serif', pack, { packOnly: true })).toBe('12pt "Liberation Serif", "Noto Serif CJK JP"')
    const once = pinFontString('12pt "PMingLiU"', pack, { packOnly: true })
    expect(once).toBe('12pt "Liberation Sans", "Noto Serif CJK JP"')
    expect(pinFontString(once, pack, { packOnly: true })).toBe(once)
  })
})

describe('the language', () => {
  it('follows the named font, and goes with the next font', () => {
    const { x, native } = make()
    x.font = '12pt "MS Mincho"'; expect(native.lang).toBe('ja-JP')
    x.font = '12pt Calibri'; expect(native.lang).toBe('en-US')
  })
  it('a run language wins only when it is Chinese, Japanese or Korean', () => {
    const { x, native } = make()
    x.font = '12pt "MS Mincho"'; x.lang = 'zh-TW'; expect(native.lang).toBe('zh-TW')
    x.lang = 'en-US'; expect(native.lang).toBe('ja-JP')
    x.font = '12pt Calibri'; expect(native.lang).toBe('en-US')
  })
  it('is the server language where nothing else says', () => {
    setLang('ko_KR.UTF-8')
    const { x, native } = make()
    x.font = '12pt Calibri'; expect(native.lang).toBe('ko-KR')
  })
  it('other languages keep their letter forms: only Asian text takes the region', () => {
    setLang('ja_JP.UTF-8')
    const { x, native } = make(), used: string[] = [], measure = native.measureText.bind(native)
    native.measureText = (text) => { used.push(native.lang); return measure(text) }
    x.font = 'italic 12pt Calibri'; x.lang = 'sr-RS'
    x.measureText('бгдпт'); x.measureText('直'); x.measureText('бгдпт')
    expect(used).toEqual(['sr-RS', 'ja-JP', 'sr-RS'])
    expect(x.lang).toBe('sr-RS')
    x.lang = 'en-US'; x.measureText('Text'); x.font = '12pt Calibri'; x.lang = 'inherit'; x.measureText('Text')
    expect(used.slice(3)).toEqual(['ja-JP', 'ja-JP'])
  })
  it('without a region, is the server’s own language, and still reads as inherited', () => {
    setLang('sr_RS.UTF-8@latin')
    const { x, native } = make()
    x.font = '12pt Calibri'; expect([native.lang, x.lang]).toEqual(['sr-RS', 'inherit'])
    setLang('C'); x.font = '13pt Calibri'; expect([native.lang, x.lang]).toEqual(['en-US', 'inherit'])
  })
  it('stays in step through save, restore, reset and resizing', () => {
    const { x, native, canvas } = make()
    x.font = '12pt Calibri'; x.lang = 'ko-KR'; x.save(); x.lang = 'zh-CN'; x.restore()
    x.font = '13pt Calibri'; expect(native.lang).toBe('ko-KR')
    x.reset(); x.font = '12pt Calibri'; expect(native.lang).toBe('en-US')
    x.lang = 'ko-KR'; x.save(); canvas.width = 60
    expect(canvas.width).toBe(60)
    x.font = '12pt Calibri'; expect(native.lang).toBe('en-US')
    x.restore(); x.font = '12pt Calibri'; expect(native.lang).toBe('en-US')
  })
  it('uses the file default inside its scope only', () => {
    const { x, native } = make()
    inDocument({ font: 'zh-TW' }, () => { x.font = '12pt Calibri'; expect(native.lang).toBe('zh-TW') })
    x.font = '12pt Calibri'; expect(native.lang).toBe('en-US')
  })
  it('is left alone with language: false', () => {
    const native = createCanvas(50, 50).getContext('2d') as unknown as Ctx, v = pinFonts(native, pack, { language: false })
    v.font = '12pt "MS Mincho"'; expect(native.lang).toBe('inherit')
    v.lang = 'en-US'; expect(native.lang).toBe('en-US')
  })
})

describe('two contexts agree', () => {
  it('a view over a pinned view is the same as one view', () => {
    const { x, native } = make(), nested = pinFonts(x, pack, { packOnly: true })
    nested.font = '12pt "Batang"'
    expect(native.font.match(/Noto Serif CJK JP/g)).toHaveLength(1)
    expect(native.lang).toBe('ko-KR')
    nested.font = '12pt Calibri'; expect(native.lang).toBe('en-US')
  })
  it('a measuring context given the font and language of a painting one resolves alike', () => {
    const a = make(), b = make()
    a.x.font = '12pt "MS Mincho"'; a.x.lang = 'en-US'
    b.x.font = a.x.font; b.x.lang = a.x.lang
    expect([b.native.font, b.native.lang]).toEqual([a.native.font, 'ja-JP'])
  })
  it('also in a slideshow, where the font string no longer names the file’s font', () => {
    const a = make({ packOnly: true }), b = make({ packOnly: true })
    a.x.font = '12pt "Batang"'
    b.x.font = a.x.font; b.x.lang = a.x.lang
    expect([b.native.font, b.native.lang]).toEqual([a.native.font, 'ko-KR'])
  })
  it('also there for a run in another language, whose Asian text takes the font’s region', () => {
    setLang('ko_KR.UTF-8')
    const a = make({ packOnly: true }), b = make({ packOnly: true }), used: string[] = []
    for (const { native } of [a, b]) { const measure = native.measureText.bind(native); native.measureText = (text) => { used.push(native.lang); return measure(text) } }
    a.x.font = '12pt "SimSun"'; a.x.lang = 'de-DE'
    for (const text of ['骨', 'Text']) { a.x.measureText(text); b.x.font = a.x.font; b.x.lang = a.x.lang; b.x.measureText(text) }
    expect(used).toEqual(['zh-CN', 'zh-CN', 'de-DE', 'de-DE'])
  })
})
