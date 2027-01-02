/**
 * The pinned open font pack (spec §7.4 rule 6) and `requiredFaces`.
 * Faces are registered under their own family and every metric-compatible
 * alias, so the painter's `font = '12pt Calibri'` lays out with Carlito.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { OpReader, Opcode } from '../../src/stream/ops'
import type { Pack, PackFace } from '../../scripts/stream-s1/fontpack-lock'
import { currentDefaults } from './cjk-document'
import { FONT_PACK_DIR } from './paths'
import { chooseLanguage, cjkFont, cjkLanguage, hasOwnForms, needsCjkFont, NOTO, serverLanguage, serverTag, type CjkFont } from './cjk-fonts'

export const PACK_DIR = FONT_PACK_DIR

const packs = new Map<string, Pack>()
export function loadPack(dir = PACK_DIR): Pack {
  let p = packs.get(dir)
  if (!p) { p = JSON.parse(readFileSync(join(dir, 'pack.json'), 'utf8')) as Pack; packs.set(dir, p) }
  return p
}

interface FontRegistry { registerFromPath(path: string, alias?: string, descriptors?: Pick<PackFace, 'weight' | 'style'>): unknown }

/** Registers every face under its family and each alias, with the weight and style the pack lists for it: of a family's
 * faces registered without them, the last one draws every style (idempotent per registry). */
const registered = new WeakSet<object>()
export function registerPack(fonts: FontRegistry, pack = loadPack(), dir = PACK_DIR): void {
  if (registered.has(fonts)) return
  for (const face of pack.faces) {
    const path = join(dir, face.file), descriptors = { weight: face.weight, style: face.style }
    fonts.registerFromPath(path, face.family, descriptors)
    for (const [alias, target] of Object.entries(pack.aliases)) if (target === face.family) fonts.registerFromPath(path, alias, descriptors)
  }
  registered.add(fonts)
}

export interface ParsedFont { families: string[]; weight: 400 | 700; italic: boolean }

/** Minimal CSS `font` shorthand parse: [style] [variant] [weight] [stretch] size[/lh] families. */
export function parseFont(font: string): ParsedFont | undefined {
  const m = /^\s*((?:[^\s"',]+\s+)*?)([\d.]+(?:px|pt|em|rem|%)(?:\/[^\s]+)?)\s+(.+)$/i.exec(font)
  if (!m) return undefined
  const pre = m[1]!.trim().toLowerCase().split(/\s+/).filter(Boolean)
  let weight: 400 | 700 = 400, italic = false
  for (const t of pre) {
    if (t === 'italic' || t === 'oblique') italic = true
    else if (t === 'bold' || t === 'bolder' || (/^\d+$/.test(t) && Number(t) >= 600)) weight = 700
  }
  const families = m[3]!.split(',').map((s) => s.trim().replace(/^["']|["']$/g, '')).filter(Boolean)
  return { families, weight, italic }
}

/** The pack face a `font` string resolves to, or undefined when its first
 * family is not a pack family/alias (fail-closed: no system-font fallback
 * is ever counted as pinned). */
export function faceFor(font: string, pack: Pack): PackFace | undefined {
  const p = parseFont(font)
  const first = p?.families[0]?.toLowerCase()
  if (!p || !first) return undefined
  const alias = Object.entries(pack.aliases).find(([a]) => a.toLowerCase() === first)?.[1]
  const family = alias ?? pack.faces.find((f) => f.family.toLowerCase() === first)?.family
  if (!family) return undefined
  return pack.faces.find((f) => f.family === family && f.weight === p.weight && f.style === (p.italic ? 'italic' : 'normal'))
}

export interface FaceUse { faces: string[]; unpinned: string[] }

/** Face ids every GLYPH_RUN in `ops` paints with, and the font strings that
 * resolve to no pack face, or set Chinese, Japanese or Korean text, which no
 * pack face has (those make the unit not command-eligible). When
 * `hostDraws` says the server lacks glyphs for any of it too, that text counts
 * by its font alone: the reader's browser should draw it. So does all text
 * from op `pageOps` on, the viewer's mark: it does not decide for the page. */
export function facesUsed(ops: Uint8Array, pack = loadPack(), hostDraws: (text: string) => boolean = () => true, pageOps = Infinity): FaceUse {
  const faces = new Set<string>(), unpinned = new Set<string>()
  const stack: string[] = [], asian = new Set<string>()
  let font = '10px sans-serif', drawable = true
  const count = (f: string) => { const face = faceFor(f, pack); if (face) faces.add(face.id); else unpinned.add(f) }
  let at = 0
  for (const op of new OpReader(ops)) {
    const ofPage = at++ < pageOps
    if (op.code === Opcode.STATE_PUSH) stack.push(font)
    else if (op.code === Opcode.STATE_POP) font = stack.pop() ?? font
    else if (op.code === Opcode.STATE_SETUP && op.fields.font !== undefined) font = op.fields.font
    else if (op.code === Opcode.GLYPH_RUN) {
      if (ofPage && needsCjkFont(op.text)) { asian.add(font); drawable &&= hostDraws(op.text) }
      else count(font)
    }
  }
  for (const f of asian) if (drawable) unpinned.add(f); else count(f)
  return { faces: [...faces].sort(), unpinned: [...unpinned].sort() }
}

/** Manifest `recorder.requiredFaces` (§6.2): identity only, never bytes. */
export function requiredFacesOf(faceIds: Iterable<string>, pack = loadPack()): Array<{ id: string; hash: string; alias?: string }> {
  const ids = new Set(faceIds)
  return pack.faces.filter((f) => ids.has(f.id)).map((f) => {
    const aliases = Object.entries(pack.aliases).filter(([, t]) => t === f.family).map(([a]) => a)
    return { id: f.id, hash: f.hash96, ...(aliases.length ? { alias: aliases.join(',') } : {}) }
  })
}

/** §7.4 rule 4: a unit using any face the client reported missing (or any
 * unpinned font) streams as a raster. */
export function unitNeedsRaster(use: FaceUse, missingFaces: readonly string[]): boolean {
  return use.unpinned.length > 0 || use.faces.some((f) => missingFaces.includes(f))
}

/** Rewrites alias families in a `font` string to their pack family, quoted
 * (`bold 12pt Calibri` → `bold 12pt "Carlito"`). An installed system face of
 * the alias name (Arial, Times New Roman on macOS) would otherwise win over
 * the alias registration, so pinning happens on the name, not the registry.
 * A string whose first family is a listed Chinese, Japanese or Korean font also gets the matching Noto family, last:
 * the file's own font still wins where it is installed, and Latin letters keep the font they had. */
export function pinFontString(font: string, pack: Pack, o: { packOnly?: boolean } = {}): string {
  const m = /^(\s*(?:[^\s"',]+\s+)*?[\d.]+(?:px|pt|em|rem|%)(?:\/[^\s]+)?\s+)(.+)$/i.exec(font)
  if (!m) return font
  let changed = false
  const families: string[] = []
  const cjk = cjkFont(m[2]!.split(',', 1)[0]!.trim().replace(/^["']|["']$/g, ''))
  let noto = cjk && NOTO[cjk.style]
  for (const raw of m[2]!.split(',')) {
    const name = raw.trim().replace(/^["']|["']$/g, '')
    // A family this function added before (a string read back from a context) goes last again.
    if (o.packOnly && (name === NOTO.serif || name === NOTO.sans)) { noto ??= name; continue }
    const target = Object.entries(pack.aliases).find(([a]) => a.toLowerCase() === name.toLowerCase())?.[1]
    if (target) { changed = true; families.push(`"${target}"`); continue }
    if (!o.packOnly) { families.push(raw.trim()); continue }
    // Pack-only (Task 14 ruling): a pack family stays; a generic maps to its pack family; anything else is dropped,
    // so the canvas never falls through to a host face.
    const own = pack.faces.find((f) => f.family.toLowerCase() === name.toLowerCase())?.family
    const generic = PACK_GENERIC[name.toLowerCase()]
    changed = true
    if (own) families.push(`"${own}"`)
    else if (generic) families.push(`"${generic}"`)
  }
  if (o.packOnly && families.length === 0) families.push(`"${PACK_FALLBACK}"`)
  const unique = o.packOnly ? [...new Set(families)] : families
  if (noto && !unique.includes(`"${noto}"`)) {
    // With no other font to fall back on, Latin letters are drawn in Liberation Serif: keep it ahead of Noto's own.
    const present = unique.map((f) => f.replace(/^["']|["']$/g, '').toLowerCase())
    if (!present.some((f) => f in PACK_GENERIC || pack.faces.some((face) => face.family.toLowerCase() === f))) unique.push('"Liberation Serif"')
    unique.push(`"${noto}"`)
    changed = true
  }
  return changed ? `${m[1]}${unique.join(', ')}` : font
}

/** Pack-only resolution: the generic CSS families, and the face a font string with no pack family falls back to. */
export const PACK_FALLBACK = 'Liberation Sans'
const PACK_GENERIC: Record<string, string> = { 'sans-serif': 'Liberation Sans', serif: 'Liberation Serif', monospace: 'Liberation Mono', 'system-ui': 'Liberation Sans', cursive: 'Liberation Sans', fantasy: 'Liberation Sans', 'ui-sans-serif': 'Liberation Sans', 'ui-serif': 'Liberation Serif', 'ui-monospace': 'Liberation Mono' }

/** Joins a run's language and its font's region in a `lang` read back (a private-use part, so still a valid language name). */
const REGION_MARK = '-x-ov-'
const TEXT_METHODS: ReadonlySet<PropertyKey> = new Set(['fillText', 'strokeText', 'measureText'])

const resets = new WeakMap<object, () => void>()
/** Tells a pinned view that its canvas was resized, which clears the canvas's state and its save stack. */
export function resetPinned(view: object): void { resets.get(view)?.() }

/**
 * A 2-D context view whose `font` setter pins alias families, and which keeps the canvas language on the region of the
 * text to come (`chooseLanguage`): the painter's own `lang`, the font's name, the file's defaults, the server's
 * language. The canvas itself always gets a named one: `inherit` would let it read more settings (`LANGUAGE`) than
 * the layout fingerprint covers. Text in another language with letter forms of its own keeps that one (`hasOwnForms`). Reading `lang` back gives what a context that copies `font` and `lang` draws alike.
 * `language: false`: names only (a recorded context, whose backing canvas is pinned and measures for it).
 * Methods are bound once per name; every other property passes through.
 */
export function pinFonts<T extends object>(ctx: T, pack: Pack, o: { packOnly?: boolean; language?: boolean } = {}): T {
  const bound = new Map<PropertyKey, unknown>()
  const native = ctx as { lang?: string }
  // What the painter asked for, which the canvas itself no longer shows once a language is chosen.
  let state: { requested: string; font?: Pick<CjkFont, 'language'> } = { requested: 'inherit' }, stack: Array<typeof state> = []
  const reset = () => { state = { requested: 'inherit' }; stack = [] }
  const language = o.language !== false && 'lang' in ctx
  const setNative = (lang: string) => { if (native.lang !== lang) native.lang = lang }
  const region = () => chooseLanguage({ ...state, file: currentDefaults(), server: serverLanguage(), fallback: serverTag() })
  const apply = () => setNative(hasOwnForms(state.requested) ? state.requested : region())
  /** `lang` as read back: enough for a context that copies it with `font` to draw alike. */
  const readBack = () => {
    const { requested, font } = state
    // A pack-only font string has lost the file's font, so its region goes along.
    if (hasOwnForms(requested)) return o.packOnly && font ? `${requested}${REGION_MARK}${font.language}` : requested
    const named = cjkLanguage(requested) ?? font?.language ?? currentDefaults()?.font ?? serverLanguage() ?? currentDefaults()?.setting
    return !named && (requested === '' || requested === 'inherit') ? 'inherit' : native.lang
  }
  const before: Record<string, () => void> = {
    save: () => { stack.push(state) },
    restore: () => { state = stack.pop() ?? state },
    reset,
  }
  const view = new Proxy(ctx, {
    get(target, key) {
      if (key === 'lang' && language) return readBack()
      const v = Reflect.get(target, key, target)
      if (typeof v !== 'function') return v
      let b = bound.get(key)
      if (!b) {
        const method = (v as (...a: unknown[]) => unknown).bind(target)
        const track = language && typeof key === 'string' && Object.hasOwn(before, key) ? before[key] : undefined
        if (language && TEXT_METHODS.has(key)) b = (...args: unknown[]) => {
          if (!hasOwnForms(state.requested) || !needsCjkFont(String(args[0]))) return method(...args)
          setNative(region())
          try { return method(...args) } finally { apply() }
        }
        else b = track ? (...args: unknown[]) => { track(); return method(...args) } : method
        bound.set(key, b)
      }
      return b
    },
    set(target, key, value) {
      if (typeof value === 'string' && key === 'font') {
        const ok = Reflect.set(target, key, pinFontString(value, pack, o), target), parsed = language ? parseFont(value) : undefined
        if (parsed) { state = { requested: state.requested, font: cjkFont(parsed.families[0]) }; apply() }
        return ok
      }
      if (typeof value === 'string' && key === 'lang' && language) {
        const [requested, mark] = value.split(REGION_MARK, 2) as [string, string?], region = cjkLanguage(mark)
        state = { ...state, requested, ...(region ? { font: { language: region } } : {}) }
        apply()
        return true
      }
      return Reflect.set(target, key, value, target)
    },
  })
  resets.set(view, reset)
  return view
}
