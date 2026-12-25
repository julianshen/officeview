/**
 * Macro detection for OOXML packages. A macro-enabled file is read exactly
 * like its macro-free sibling; this module only reports that macros are there
 * and what in the document points at one. Nothing here opens a VBA project or
 * evaluates a macro sheet, and reporting a macro never triggers execution.
 *
 * A package without a VBA project or an Excel 4.0 macro sheet costs one
 * bounded read of the main part's relationships and no more.
 */
import type { OfficePackage } from './zip'

type MacroPackage = Pick<OfficePackage, 'has' | 'paths' | 'declaredSize' | 'prefixText'>

export interface MacroBinding {
  /** The part that holds the reference, e.g. `xl/drawings/drawing1.xml`. */
  where: string
  /** The macro name as the file writes it, e.g. `Module1.Refresh` or `[0]!Refresh`. */
  name: string
}

export interface MacroInfo {
  /** `vba`: a VBA project part. `xlm`: an Excel 4.0 macro sheet. */
  kind: 'vba' | 'xlm'
  /** The part that holds the macros, e.g. `xl/vbaProject.bin` or `xl/macrosheets/sheet1.xml`. */
  part: string
  /** The part's uncompressed size as the package declares it (0 when it declares none). */
  bytes: number
  /** A VBA project signature part is attached. The signature is not verified. */
  signed: boolean
  /** What in the document refers to a macro (buttons, shapes, fields, links). Listed on the first entry only. */
  bindings: MacroBinding[]
}

/** The line the viewer shows for a file that carries macros. */
export const MACRO_NOTICE = 'This file contains macros. They are not run.'

/** The stream manifest's notice code for a document whose upload carries macros. */
export const MACROS_NOTICE_CODE = 'macros-not-run'

export type MacroHostKind = 'docx' | 'xlsx' | 'pptx'

const MAIN: Record<MacroHostKind, { dir: string; name: string }> = {
  docx: { dir: 'word', name: 'document.xml' },
  xlsx: { dir: 'xl', name: 'workbook.xml' },
  pptx: { dir: 'ppt', name: 'presentation.xml' },
}
const RELS_MAX_BYTES = 4 * 1024 * 1024
const SCAN_MAX_BYTES = 4 * 1024 * 1024
/** Parts scanned for bindings, and bindings kept: a report, not an index. */
export const MACRO_SCAN_MAX_PARTS = 64
export const MACRO_MAX_BINDINGS = 256
const NAME_MAX = 255

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }
function unescapeXml(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (all, e: string) => {
    if (e[0] !== '#') return ENTITIES[e]
    const code = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : all
  })
}

function attrOf(tag: string, name: string): string | undefined {
  const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag)
  return m ? unescapeXml(m[1] ?? m[2]) : undefined
}

function resolve(dir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const out = dir.split('/')
  for (const seg of target.split('/')) {
    if (seg === '..') out.pop()
    else if (seg !== '.' && seg !== '') out.push(seg)
  }
  return out.join('/')
}

interface Rel { type: string; target: string }
async function relsOf(pkg: MacroPackage, part: string): Promise<Rel[]> {
  const slash = part.lastIndexOf('/')
  const path = `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`
  if (!pkg.has(path)) return []
  let text: string | undefined
  try { text = await pkg.prefixText(path, RELS_MAX_BYTES) } catch { return [] }
  const rels: Rel[] = []
  for (const m of (text ?? '').matchAll(/<(?:\w+:)?Relationship\b([^>]*)>/g)) {
    const type = attrOf(m[1], 'Type'), target = attrOf(m[1], 'Target')
    if (type && target && attrOf(m[1], 'TargetMode') !== 'External') rels.push({ type, target: resolve(part.slice(0, Math.max(slash, 0)), target) })
  }
  return rels
}

type Scan = { parts: (paths: string[]) => string[]; find: (text: string) => Iterable<string> }
const all = (re: RegExp, group = 1) => function* (text: string): Iterable<string> { for (const m of text.matchAll(re)) yield unescapeXml(m[group]) }
const numbered = (prefix: string, ext: string) => (paths: string[]) => paths.filter(p => p.startsWith(prefix) && p.endsWith(ext) && !p.includes('/_rels/')).sort((a, b) => a.length - b.length || (a < b ? -1 : 1))

const SCANS: Record<MacroHostKind, Scan[]> = {
  xlsx: [
    { parts: numbered('xl/drawings/drawing', '.xml'), find: all(/<(?:\w+:)?(?:sp|pic|graphicFrame|cxnSp|grpSp)\b[^>]*?\smacro="([^"]+)"/g) },
    { parts: numbered('xl/drawings/vmlDrawing', '.vml'), find: all(/<(?:\w+:)?FmlaMacro\b[^>]*>([^<]+)</g) },
    { parts: () => ['xl/workbook.xml'], find: function* (text) {
      for (const m of text.matchAll(/<(?:\w+:)?definedName\b([^>]*)>/g)) {
        const name = attrOf(m[1], 'name')
        if (name && [attrOf(m[1], 'vbProcedure'), attrOf(m[1], 'xlm')].some(v => v === '1' || v === 'true')) yield name
      }
    } },
  ],
  docx: [
    { parts: () => ['word/document.xml'], find: all(/\bMACROBUTTON\s+([^\s<"]+)/g) },
    { parts: () => ['word/vbaData.xml'], find: all(/\bmacroName="([^"]+)"/g) },
  ],
  pptx: [
    { parts: numbered('ppt/slides/slide', '.xml'), find: function* (text) {
      for (const m of text.matchAll(/\baction="ppaction:\/\/macro\?name=([^"]+)"/g)) {
        const raw = unescapeXml(m[1])
        try { yield decodeURIComponent(raw) } catch { yield raw }
      }
    } },
  ],
}

async function bindingsOf(pkg: MacroPackage, kind: MacroHostKind): Promise<MacroBinding[]> {
  const out: MacroBinding[] = []
  const seen = new Set<string>()
  const paths = pkg.paths()
  let budget = MACRO_SCAN_MAX_PARTS
  for (const scan of SCANS[kind]) {
    for (const part of scan.parts(paths)) {
      if (budget-- <= 0 || out.length >= MACRO_MAX_BINDINGS) return out
      if (!pkg.has(part)) continue
      let text: string | undefined
      try { text = await pkg.prefixText(part, SCAN_MAX_BYTES) } catch { continue }
      for (const found of scan.find(text ?? '')) {
        const name = found.trim().slice(0, NAME_MAX)
        const key = `${part}\n${name}`
        if (!name || seen.has(key)) continue
        seen.add(key)
        out.push({ where: part, name })
        if (out.length >= MACRO_MAX_BINDINGS) return out
      }
    }
  }
  return out
}

/**
 * The macros a package carries, or undefined when it carries none. The VBA
 * project is found through the main part's relationship (or, without one, at
 * its conventional path); macro sheets through the workbook's relationships.
 */
export async function detectMacros(pkg: MacroPackage, kind: MacroHostKind): Promise<MacroInfo[] | undefined> {
  const { dir, name } = MAIN[kind]
  const rels = await relsOf(pkg, `${dir}/${name}`)
  const found: MacroInfo[] = []
  const add = async (macroKind: MacroInfo['kind'], part: string) => {
    if (!pkg.has(part) || found.some(m => m.part === part)) return
    const signed = macroKind === 'vba' && (await relsOf(pkg, part)).some(r => /\/vbaProjectSignature\w*$/.test(r.type) && pkg.has(r.target))
    found.push({ kind: macroKind, part, bytes: pkg.declaredSize(part) ?? 0, signed, bindings: [] })
  }
  for (const rel of rels) if (rel.type.endsWith('/vbaProject')) await add('vba', rel.target)
  if (!found.length) await add('vba', `${dir}/vbaProject.bin`)
  if (kind === 'xlsx') for (const rel of rels) if (/\/xl(?:Intl)?Macrosheet$/.test(rel.type)) await add('xlm', rel.target)
  if (!found.length) return undefined
  found[0].bindings = await bindingsOf(pkg, kind)
  return found
}
