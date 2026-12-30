/** Small Word, Excel and PowerPoint files whose text names chosen fonts, for the Chinese, Japanese and Korean font tests. */
import JSZip from 'jszip'
import { flyInDeck } from '../../../src/testdata/show-decks'

export interface Line { font: string; text: string }

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PKG = 'http://schemas.openxmlformats.org/package/2006'
const MAIN = 'application/vnd.openxmlformats-officedocument.'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'

function zip(files: Record<string, string | undefined>): Promise<Uint8Array> {
  const z = new JSZip()
  for (const [path, body] of Object.entries(files)) if (body !== undefined) z.file(path, XML + body)
  return z.generateAsync({ type: 'uint8array' })
}
const types = (parts: Record<string, string>) => `<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${Object.entries(parts).map(([part, type]) => `<Override PartName="/${part}" ContentType="${MAIN}${type}+xml"/>`).join('')}</Types>`
const rels = (targets: Record<string, string>) => `<Relationships xmlns="${PKG}/relationships">${Object.entries(targets).map(([type, target], i) => `<Relationship Id="r${i + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`

export interface DocxOptions {
  lines: readonly Line[]
  /** `w:rFonts w:eastAsia` of the document defaults. */
  defaultFont?: string
  /** The theme's minor East Asian font. */
  themeFont?: string
  /** `w:themeFontLang w:eastAsia`. */
  themeLang?: string
  /** `w:lang w:eastAsia` of the document defaults. */
  defaultLang?: string
  /** Replaces a part's content; `undefined` leaves the part out. */
  parts?: Record<string, string | undefined>
}
/** A one-page document: each line in Calibri, with its font as the East Asian one. */
export function cjkDocx(o: DocxOptions): Promise<Uint8Array> {
  const themed = o.themeFont !== undefined
  return zip({
    '[Content_Types].xml': types({ 'word/document.xml': 'wordprocessingml.document.main', 'word/styles.xml': 'wordprocessingml.styles', 'word/settings.xml': 'wordprocessingml.settings', ...(themed ? { 'word/theme/theme1.xml': 'theme' } : {}) }),
    '_rels/.rels': rels({ officeDocument: 'word/document.xml' }),
    'word/_rels/document.xml.rels': rels({ styles: 'styles.xml', settings: 'settings.xml', ...(themed ? { theme: 'theme/theme1.xml' } : {}) }),
    'word/document.xml': `<w:document ${W}><w:body>${o.lines.map(({ font, text }) => `<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="${font}"/><w:sz w:val="48"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`).join('')}<w:sectPr><w:pgSz w:w="12240" w:h="5000"/><w:pgMar w:top="500" w:bottom="500" w:left="500" w:right="500"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr>${o.defaultFont ? `<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="${o.defaultFont}"/>` : ''}${o.defaultLang ? `<w:lang w:val="en-US" w:eastAsia="${o.defaultLang}"/>` : ''}</w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
    'word/settings.xml': `<w:settings ${W}>${o.themeLang ? `<w:themeFontLang w:val="en-US" w:eastAsia="${o.themeLang}"/>` : ''}</w:settings>`,
    'word/theme/theme1.xml': themed ? `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:fontScheme name="F"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="${o.themeFont}"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>` : undefined,
    ...o.parts,
  })
}

export interface XlsxOptions { lines: readonly Line[]; /** The workbook's first font. */ defaultFont?: string; charset?: number; parts?: Record<string, string | undefined> }
/** A one-sheet workbook: one line per row, in its font. */
export function cjkXlsx(o: XlsxOptions): Promise<Uint8Array> {
  return zip({
    '[Content_Types].xml': types({ 'xl/workbook.xml': 'spreadsheetml.sheet.main', 'xl/worksheets/sheet1.xml': 'spreadsheetml.worksheet', 'xl/styles.xml': 'spreadsheetml.styles' }),
    '_rels/.rels': rels({ officeDocument: 'xl/workbook.xml' }),
    'xl/_rels/workbook.xml.rels': rels({ worksheet: 'worksheets/sheet1.xml', styles: 'styles.xml' }),
    'xl/workbook.xml': `<workbook ${S} xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
    'xl/styles.xml': `<styleSheet ${S}><fonts count="${o.lines.length + 1}"><font><sz val="11"/><name val="${o.defaultFont ?? 'Calibri'}"/>${o.charset === undefined ? '' : `<charset val="${o.charset}"/>`}</font>${o.lines.map(({ font }) => `<font><sz val="20"/><name val="${font}"/></font>`).join('')}</fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs><cellXfs count="${o.lines.length + 1}">${[0, ...o.lines.map((_, i) => i + 1)].map((i) => `<xf fontId="${i}" applyFont="1" xfId="0"/>`).join('')}</cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<worksheet ${S}><cols><col min="1" max="1" width="60" customWidth="1"/></cols><sheetData>${o.lines.map(({ text }, i) => `<row r="${i + 1}" ht="30" customHeight="1"><c r="A${i + 1}" s="${i + 1}" t="inlineStr"><is><t>${text}</t></is></c></row>`).join('')}</sheetData></worksheet>`,
    ...o.parts,
  })
}

/** An animated slide (so it also has a show plan): each line in Calibri, with its font as the East Asian one and its run language. */
export async function cjkPptx(o: { lines: ReadonlyArray<Line & { lang?: string }> }): Promise<Uint8Array> {
  const z = await JSZip.loadAsync(await flyInDeck()), part = 'ppt/slides/slide1.xml', slide = await z.file(part)!.async('string')
  const text = o.lines.map(({ font, text: t, lang }) => `<a:p><a:r><a:rPr${lang ? ` lang="${lang}"` : ''} sz="2400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Calibri"/><a:ea typeface="${font}"/></a:rPr><a:t>${t}</a:t></a:r></a:p>`).join('') || '<a:p/>'
  const changed = slide.replace(/<a:p>(?:(?!<\/a:p>).)*Fly in.*?<\/a:p>/s, () => text)
  if (changed === slide) throw new Error('the deck has no "Fly in" text to replace')
  z.file(part, changed)
  return z.generateAsync({ type: 'uint8array' })
}

/** A run of speaker notes, with its language. */
export const noteRun = (text: string, lang?: string) => `<a:r><a:rPr${lang ? ` lang="${lang}"` : ''}/><a:t>${text}</a:t></a:r>`
/** A deck of one empty slide whose speaker notes are one paragraph of these runs. */
export async function cjkNotes(runs: string): Promise<Uint8Array> {
  const z = await JSZip.loadAsync(await cjkPptx({ lines: [] })), rels = 'ppt/slides/_rels/slide1.xml.rels'
  z.file(rels, (await z.file(rels)!.async('string')).replace('</Relationships>', `<Relationship Id="rNotes" Type="${REL}/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>`))
  z.file('ppt/notesSlides/notesSlide1.xml', `<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="N"/><p:cNvSpPr/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p>${runs}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`)
  z.file('[Content_Types].xml', (await z.file('[Content_Types].xml')!.async('string')).replace('</Types>', `<Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="${MAIN}presentationml.notesSlide+xml"/></Types>`))
  return z.generateAsync({ type: 'uint8array' })
}
