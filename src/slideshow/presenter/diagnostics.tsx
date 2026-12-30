/**
 * The Presenter View diagnostics panel (slideshow spec 5.2, 6.4): approximate,
 * pending and refused effects listed in a collapsible panel, never on the
 * audience picture. The show's sink already deduplicates by code, slide and
 * effect, so each entry appears once; the panel only groups them.
 */
import type { ReactElement } from 'react'
import { show } from '../../i18n/en/show'
import { DIAGNOSTIC_CODES, type DiagnosticClass } from '../diagnostics'
import type { SlideShowDiagnostic } from '../types'
import { showWords, type ShowWords } from '../words'

export type DiagnosticKind = 'refused' | 'approximate' | 'pending' | 'other'

const KINDS = [
  ['refused', /refused|unknown|unsupported|blocked|limit|invalid|unreadable|failed|missing|denied/, 'show.refused'],
  ['approximate', /approx|stand-in|whole|fallback|inherited|scale|ladder|stepdown|placeholder/, 'show.approximate'],
  ['pending', /pending|autoplay|requires|kiosk|prime/, 'show.pending'],
  ['other', /(?:)/, 'show.otherNotes'],
] as const satisfies ReadonlyArray<readonly [DiagnosticKind, RegExp, string]>

/**
 * The panel group says what the presenter sees; the catalogue class (`DIAGNOSTIC_CODES`) says why. A catalogued
 * code follows its class: `refused` → Refused, `approximate` and `stand-in` → Approximate, `info` → Other notes.
 * `resource` (platform or memory pressure) covers outcomes the presenter sees differently, so each such code the
 * presenter is likely to meet is placed here: Refused when the thing did not happen (no popup, no styles, a clip
 * not decoded), Approximate when it happened in a reduced form, Pending when a click or a retry can still start
 * it. These entries may only refine a `resource` code; tests/slideshow-presenter-view.test.tsx checks that every
 * other entry agrees with the class. Anything else (other `resource` codes, uncatalogued codes) is read from its wording.
 */
export const PANEL_KIND: Readonly<Record<string, DiagnosticKind>> = {
  'presenter-paint': 'refused',
  'presenter-thumbnail-approximate': 'approximate',
  'presenter-styles-blocked': 'refused',
  'presenter-window-failed': 'refused',
  'presenter-surface': 'approximate',
  'preview-prime': 'pending',
  'popup-blocked': 'refused',
  'fullscreen-refused': 'refused',
  'placement-permission-denied': 'refused',
  'placement-api-missing': 'refused',
  'placement-single-screen': 'other',
  'placement-failed': 'refused',
  'placement-fullscreen-refused': 'refused',
  'media-autoplay': 'pending',
  'media-codec': 'refused',
  'media-error': 'refused',
  'text-build-whole': 'approximate',
  'transition-shader-fallback': 'approximate',
}

const BY_CLASS: Readonly<Partial<Record<DiagnosticClass, DiagnosticKind>>> = {
  refused: 'refused', approximate: 'approximate', 'stand-in': 'approximate', info: 'other',
}

/** The panel group of a diagnostic: an explicit entry first, then the catalogue class, else read from its code (and effect). */
export function diagnosticKind(d: SlideShowDiagnostic): DiagnosticKind {
  const own = (o: object) => Object.prototype.hasOwnProperty.call(o, d.code)
  const known = own(PANEL_KIND) ? PANEL_KIND[d.code] : own(DIAGNOSTIC_CODES) ? BY_CLASS[DIAGNOSTIC_CODES[d.code]] : undefined
  if (known) return known
  const s = `${d.code} ${d.effect ?? ''}`
  return KINDS.find(([, re]) => re.test(s))![0]
}

/** What a presenter can cause or put right, by its English sentence. */
const PLAIN = new Map((['show.popupBlocked', 'show.fullscreenRefused', 'show.permissionDenied', 'show.noPlacement', 'show.oneScreen', 'show.noScreenDetails', 'show.displayNeedsClick'] as const).map((key) => [show[key] as string, key]))
/** The same, for the codes whose sentences carry details. */
const WITH_DETAIL = new Map([['presenter-window-failed', 'show.windowFailed'], ['media-autoplay', 'show.mediaRefused'], ['media-codec', 'show.mediaCodec'], ['media-error', 'show.mediaError']] as const)

/** What the panel says of a diagnostic. One about how an effect is drawn keeps its English sentence, under a translated heading. */
function described({ code, message, slideIndex }: SlideShowDiagnostic, { t }: ShowWords): { text: string; english: boolean } {
  const plain = PLAIN.get(message), detailed = WITH_DETAIL.get(code as 'media-error')
  const text = plain ? t(plain) : detailed ? t(detailed, { raw: message }) : message
  return slideIndex === undefined ? { text, english: !plain && !detailed } : { text: t('show.slideNote', { n: slideIndex + 1, text }), english: false }
}

export function DiagnosticsPanel({ list, words = showWords() }: { list: readonly SlideShowDiagnostic[]; words?: ShowWords }): ReactElement {
  const { t, tag } = words
  return (
    <details data-officeview-presenter-diagnostics="" lang={tag}>
      <summary>{t('show.effectNotes', { n: list.length })}</summary>
      {list.length === 0 && <p>{t('show.allAsAuthored')}</p>}
      {KINDS.map(([kind, , title]) => {
        const items = list.filter((d) => diagnosticKind(d) === kind)
        if (!items.length) return null
        return (
          <section key={kind} data-kind={kind} aria-label={t(title)}>
            <h3>{t(title)}</h3>
            <ul>
              {items.map((d, i) => { const { text, english } = described(d, words); return <li key={i} lang={english ? tag && 'en' : undefined}>{text}</li> })}
            </ul>
          </section>
        )
      })}
    </details>
  )
}
