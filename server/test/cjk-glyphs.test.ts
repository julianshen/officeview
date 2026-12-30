/**
 * Real glyphs: with Noto CJK installed, the font string and language each job hands the canvas draw the regional shapes
 * and the style the file asks for. Runs only with OV_CJK_REQUIRED=1 (the `server-cjk` CI job), and then needs the fonts.
 */
import { createCanvas, GlobalFonts } from '@napi-rs/canvas'
import { afterAll, beforeAll, describe, expect, it } from 'bun:test'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { NOTO, type CjkLanguage } from '../src/cjk-fonts'
import { loadPack, pinFontString } from '../src/fonts'
import { DocumentHost } from '../src/render'
import { cjkDocx, cjkNotes, cjkPptx, cjkXlsx, noteRun } from './fixtures/cjk-files'
import { recordTextCalls, type TextCall } from './fixtures/text-calls'

const DIR = '/usr/share/fonts/opentype/noto'
const REGIONS: Record<CjkLanguage, string> = { 'zh-CN': 'SC', 'zh-TW': 'TC', 'zh-HK': 'HK', 'ja-JP': 'JP', 'ko-KR': 'KR' }
const LANGUAGES = Object.keys(REGIONS) as CjkLanguage[]
const STYLES = ['serif', 'sans'] as const
type Style = (typeof STYLES)[number]
/** Together these tell every two regions apart, in both styles (checked below). */
const SAMPLE = [...'直骨令海角述逸化返曜次平今']
/** A listed font of each region and style, and one whose name says nothing. */
const FONTS: Record<CjkLanguage, Record<Style, string>> = {
  'zh-CN': { serif: '宋体', sans: '微软雅黑' }, 'zh-TW': { serif: '新細明體', sans: '微軟正黑體' }, 'zh-HK': { serif: '細明體_HKSCS', sans: 'PingFang HK' },
  'ja-JP': { serif: 'ＭＳ 明朝', sans: 'メイリオ' }, 'ko-KR': { serif: '바탕', sans: '맑은 고딕' },
}

/** The single fonts of a collection, so that a reference depends on neither name matching nor language. */
function split(file: string): Array<{ name: string; bytes: Buffer }> {
  const b = readFileSync(file)
  return Array.from({ length: b.readUInt32BE(8) }, (_, i) => {
    const at = b.readUInt32BE(12 + 4 * i), tables = b.readUInt16BE(at + 4), head = Buffer.from(b.subarray(at, at + 12 + 16 * tables)), parts = [head]
    let end = head.length, name = ''
    for (let t = 0; t < tables; t++) {
      const entry = 12 + 16 * t, from = head.readUInt32BE(entry + 8), length = head.readUInt32BE(entry + 12), body = Buffer.alloc((length + 3) & ~3)
      b.copy(body, 0, from, from + length)
      if (head.toString('latin1', entry, entry + 4) === 'name') name = familyName(body)
      head.writeUInt32BE(end, entry + 8)
      parts.push(body); end += body.length
    }
    return { name, bytes: Buffer.concat(parts) }
  })
}
function familyName(table: Buffer): string {
  const strings = table.readUInt16BE(4)
  for (let j = 0; j < table.readUInt16BE(2); j++) {
    const r = 6 + 12 * j
    // Windows platform, US English, name 1: the family.
    if (table.readUInt16BE(r) !== 3 || table.readUInt16BE(r + 4) !== 0x409 || table.readUInt16BE(r + 6) !== 1) continue
    const from = strings + table.readUInt16BE(r + 10)
    return Buffer.from(table.subarray(from, from + table.readUInt16BE(r + 8))).swap16().toString('utf16le')
  }
  return ''
}

const draw = (families: string, lang: string, text: string, variant = '') => {
  const c = createCanvas(110, 110), x = c.getContext('2d') as unknown as { font: string; lang: string; fillText(t: string, x: number, y: number): void; getImageData(x: number, y: number, w: number, h: number): { data: Uint8ClampedArray } }
  x.font = `${variant}80px ${families}`
  x.lang = lang
  x.fillText(text, 10, 80)
  return Bun.hash(x.getImageData(0, 0, 110, 110).data).toString(36)
}
const familiesOf = (font: string) => font.replace(/^.*?\d(?:px|pt)\s+/, '')

describe.skipIf(process.env.OV_CJK_REQUIRED !== '1')('glyphs drawn with Noto CJK', () => {
  const temp = mkdtempSync(join(tmpdir(), 'ov-cjk-')), reference = {} as Record<Style, Record<CjkLanguage, string[]>>
  beforeAll(() => {
    const installed = new Set(GlobalFonts.families.map((f) => f.family))
    for (const family of Object.values(NOTO)) if (!installed.has(family)) throw new Error(`${family} is not installed (apt-get install fonts-noto-cjk)`)
    for (const style of STYLES) {
      reference[style] = {} as Record<CjkLanguage, string[]>
      const word = style === 'serif' ? 'Serif' : 'Sans', fonts = split(join(DIR, `Noto${word}CJK-Regular.ttc`))
      for (const language of LANGUAGES) {
        const font = fonts.find((f) => f.name === `Noto ${word} CJK ${REGIONS[language]}`)
        if (!font) throw new Error(`no ${word} ${REGIONS[language]} in the collection: ${fonts.map((f) => f.name).join(', ')}`)
        const file = join(temp, `${word}${REGIONS[language]}.otf`), alone = `Reference ${word} ${REGIONS[language]}`
        writeFileSync(file, font.bytes)
        if (!GlobalFonts.registerFromPath(file, alone)) throw new Error(`could not register ${alone}`)
        // In English the font draws its own region's shapes; `inherit` would follow the server's LANG.
        reference[style][language] = SAMPLE.map((ch) => draw(`"${alone}"`, 'en-US', ch))
      }
    }
  })
  afterAll(() => { rmSync(temp, { recursive: true, force: true }) })

  it('the sample tells every two regions apart in both styles', () => {
    const alike = STYLES.flatMap((style) => LANGUAGES.flatMap((a, i) => LANGUAGES.slice(i + 1).filter((b) => reference[style][a].join() === reference[style][b].join()).map((b) => `${style} ${a} ${b}`)))
    expect(alike).toEqual([])
    for (const language of LANGUAGES) for (let i = 0; i < SAMPLE.length; i++) expect(reference.serif[language][i]).not.toBe(reference.sans[language][i])
  })

  const mark = { kind: 'off' } as const, clock = { day: '2026-06-01', timeZone: 'UTC' }, unit = { unitIndex: 0, scale: 1, mark, projection: 'final-raster' } as const
  /** The jobs that draw a file, each returning after its text reached the canvas. `甲` serif, `乙` sans, `丙` in Calibri. */
  const JOBS: Record<string, (language: CjkLanguage, host: DocumentHost) => Promise<void>> = {
    Word: async (language, host) => { host.render((await host.open('w', await cjkDocx({ lines: lines(language), defaultFont: FONTS[language].serif }), 'visible-only')).docKey, unit) },
    'Excel page': async (language, host) => { host.render((await host.open('x', await cjkXlsx({ lines: lines(language), defaultFont: FONTS[language].sans }), 'visible-only')).docKey, unit) },
    'Excel tile': async (language, host) => {
      const { docKey } = await host.open('t', await cjkXlsx({ lines: lines(language), defaultFont: FONTS[language].sans }), 'visible-only', { sheetMode: 'tiles' })
      await host.renderTile(docKey, { sheetIndex: 0, viewGen: 0, zoomStep: 3, dpr: 1, palette: 'light', col: 0, row: 0, mark, clock })
    },
    PowerPoint: async (language, host) => { host.render((await host.open('p', await cjkPptx({ lines: lines(language) }), 'visible-only')).docKey, unit) },
    Slideshow: async (language, host) => {
      const plan = await host.showPlan((await host.open('s', await cjkPptx({ lines: lines(language) }), 'visible-only')).docKey, { unitIndex: 0, scale: 1, motion: 'full', mark, strictMarks: false })
      if ('refused' in plan) throw new Error(plan.refused)
    },
  }
  const lines = (language: CjkLanguage) => [{ font: FONTS[language].serif, text: '甲', lang: 'en-US' }, { font: FONTS[language].sans, text: '乙', lang: 'en-US' }, { font: 'Calibri', text: '丙', lang: language }]

  /** Runs a job; the result gives, for each font and language that painted text holding `ch`, what they draw. */
  async function textOf(job: (host: DocumentHost) => Promise<unknown>) {
    const { calls, stop } = recordTextCalls()
    try { await job(new DocumentHost()) } finally { stop() }
    return (ch: string, sample: readonly string[] = SAMPLE) => {
      const found = [...new Map(calls.filter((c) => c.method !== 'measureText' && c.text.includes(ch)).map((c): [string, TextCall] => [`${familiesOf(c.font)}|${c.lang}`, c])).values()]
      expect(found.length).toBeGreaterThan(0)
      return found.map((c) => sample.map((s) => draw(familiesOf(c.font), c.lang, s)))
    }
  }
  /** The region's shapes, in either style: for text whose font says nothing about style. */
  const inRegion = (drawn: string[][], language: CjkLanguage) => { for (const d of drawn) expect([reference.serif[language], reference.sans[language]]).toContainEqual(d) }
  /** Another region than `language`, so that a test cannot pass by following the wrong one. */
  const otherThan = (language: CjkLanguage) => LANGUAGES[(LANGUAGES.indexOf(language) + 1) % LANGUAGES.length]!
  /** Runs `job` as on a server of this language. */
  async function onServer<T>(language: CjkLanguage, job: () => Promise<T>): Promise<T> {
    const saved = { LANG: process.env.LANG, LC_ALL: process.env.LC_ALL }
    process.env.LANG = `${language.replace('-', '_')}.UTF-8`; delete process.env.LC_ALL
    try { return await job() } finally { for (const k of ['LANG', 'LC_ALL'] as const) if (saved[k] === undefined) delete process.env[k]; else process.env[k] = saved[k] }
  }

  for (const [job, run] of Object.entries(JOBS)) it.each(LANGUAGES)(`${job}: %s`, async (language) => {
    const handed = await textOf((host) => run(language, host))
    for (const drawn of handed('甲')) expect(drawn).toEqual(reference.serif[language])
    for (const drawn of handed('乙')) expect(drawn).toEqual(reference.sans[language])
    inRegion(handed('丙'), language)
  })

  const viewer = { kind: 'viewer', text: '甲' } as const
  it.each(LANGUAGES)('a viewer’s name is drawn in the server’s region, whatever the file’s: %s', async (language) => {
    const file = otherThan(language), text = [{ font: FONTS[file].serif, text: '乙' }], defaultFont = FONTS[file].serif
    const page = await onServer(language, () => textOf(async (host) => host.render((await host.open('w', await cjkDocx({ lines: text, defaultFont }), 'visible-only')).docKey, { ...unit, mark: viewer })))
    const tile = await onServer(language, () => textOf(async (host) => {
      const { docKey } = await host.open('t', await cjkXlsx({ lines: text, defaultFont }), 'visible-only', { sheetMode: 'tiles' })
      await host.renderTile(docKey, { sheetIndex: 0, viewGen: 0, zoomStep: 3, dpr: 1, palette: 'light', col: 0, row: 0, mark: viewer, clock })
    }))
    for (const handed of [page, tile]) {
      inRegion(handed('甲'), language)
      for (const drawn of handed('乙')) expect(drawn).toEqual(reference.serif[file])
    }
  })

  it('a viewer’s name leaves an English page as commands; Asian text on the page makes it an image', async () => {
    const sent = async (text: string) => {
      const host = new DocumentHost(), { docKey } = await host.open(text, await cjkDocx({ lines: [{ font: 'Calibri', text }] }), 'visible-only')
      const r = host.render(docKey, { ...unit, mark: viewer, projection: 'commands' })
      return r.kind === 'raster' ? [r.kind, r.fallback] : [r.kind]
    }
    expect(await sent('Direct')).toEqual(['commands'])
    expect(await sent('直接')).toEqual(['raster', 'face-missing'])
  })

  it.each(LANGUAGES)('speaker notes in %s, and the viewer’s name on them in the server’s region', async (language) => {
    const server = otherThan(language), bytes = await cjkNotes(noteRun('A long English opening', 'en-US') + noteRun('丙', server) + noteRun('乙乙', language))
    const handed = await onServer(server, () => textOf(async (host) => host.notes((await host.open('n', bytes, 'full')).docKey, { unitIndex: 0, scale: 1, draw: true, mark: viewer })))
    inRegion(handed('乙'), language)
    inRegion(handed('甲'), server)
  })

  /** Slides in German and Serbian. `甲` serif, `乙` sans, `丙` in Calibri, which leaves the region to the server. */
  const mixed = (language: CjkLanguage) => cjkPptx({ lines: [
    { font: FONTS[language].serif, text: 'Wort甲', lang: 'de-DE' }, { font: FONTS[language].sans, text: '乙', lang: 'sr-RS' },
    { font: 'Calibri', text: '丙', lang: 'de-DE' }, { font: FONTS[language].serif, text: 'б', lang: 'sr-RS' },
  ] })
  const SLIDES: Record<string, (host: DocumentHost, docKey: string) => unknown> = {
    slide: (host, docKey) => host.render(docKey, unit),
    slideshow: async (host, docKey) => {
      const plan = await host.showPlan(docKey, { unitIndex: 0, scale: 1, motion: 'full', mark, strictMarks: false })
      if ('refused' in plan) throw new Error(plan.refused)
    },
  }
  for (const [name, run] of Object.entries(SLIDES)) it.each(LANGUAGES)(`Asian text in a German or Serbian ${name}, and Serbian letters: %s`, async (language) => {
    const server = otherThan(language), bytes = await mixed(language)
    const handed = await onServer(server, () => textOf(async (host) => run(host, (await host.open('m', bytes, 'visible-only')).docKey)))
    for (const drawn of handed('甲')) expect(drawn).toEqual(reference.serif[language])
    for (const drawn of handed('乙')) expect(drawn).toEqual(reference.sans[language])
    inRegion(handed('丙'), server)
    // Carlito, which stands in for Calibri, has a Serbian form of this letter.
    const serbian = draw('"Carlito"', 'sr-RS', 'б')
    expect(draw('"Carlito"', server, 'б')).not.toBe(serbian)
    for (const [drawn] of handed('б', ['б'])) expect(drawn).toBe(serbian)
  })

  it('Latin letters in an Asian font keep the font they had', () => {
    const pack = loadPack()
    for (const stack of ['"SimSun"', '"Meiryo"', '"SimSun", sans-serif', '"MS Mincho", sans-serif', '"SimSun", "Calibri", Carlito, Arial, Helvetica, "Liberation Sans", sans-serif']) {
      const before = stack.replace(/"Calibri"/, '"Carlito"').replace(/Arial|Helvetica/g, '"Liberation Sans"'), now = familiesOf(pinFontString(`12px ${stack}`, pack))
      expect(now).toContain(stack.includes('Meiryo') ? NOTO.sans : NOTO.serif)
      for (const text of ['A', 'g', '0', '7']) for (const variant of ['', 'bold ', 'italic ']) expect(draw(now, 'zh-CN', text, variant)).toBe(draw(before, 'inherit', text, variant))
    }
  })

  it('bold text is drawn bold', () => {
    const families = familiesOf(pinFontString('12px "SimSun", sans-serif', loadPack())), blank = draw(families, 'zh-CN', ' ')
    expect(draw(families, 'zh-CN', '直', 'bold ')).not.toBe(draw(families, 'zh-CN', '直'))
    expect(draw(families, 'zh-CN', '直', 'bold ')).not.toBe(blank)
  })
})
