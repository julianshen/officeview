/**
 * A running slideshow as the controller hands it out (ViewerShow): the session's own indices mapped to the
 * controller's pages, and inert once the show ended or the viewer opened another document.
 */
import type { ViewerError, ViewerShow } from './types'

/** The part of a show session the controller drives. */
export interface ShowSession {
  readonly slideIndex: number
  next(): void
  previous(): void
  goTo(index: number): void
  exit(): void
  readonly ended: Promise<void>
  layer?(): HTMLElement | null
  onSummon?(listener: () => void): () => void
}

export interface ShowLink {
  session: ShowSession
  /** The controller's page of a session index. */
  page(index: number): number
  /** The session index of a controller page, or -1 when the show does not play it. */
  index(page: number): number
  /** Whether the show is still this viewer's: live, ended, or gone with its document. */
  state(): 'live' | 'ended' | 'changed'
}

export function viewerShow(link: ShowLink): ViewerShow {
  const { session } = link
  let over = false
  void session.ended.then(() => { over = true })
  const state = () => {
    const s = link.state()
    return s === 'live' && over ? 'ended' : s
  }
  const live = () => state() === 'live'
  return {
    // A session that ended, or whose document went, no longer moves: its index is the last one shown.
    get page() { return link.page(session.slideIndex) },
    next() { if (live()) session.next() },
    previous() { if (live()) session.previous() },
    goTo(page): ViewerError | undefined {
      const s = state()
      if (s === 'changed') return { error: 'document-changed', message: 'the viewer opened another document; its slideshow is over' }
      if (s === 'ended') return { error: 'not-ready', message: 'the slideshow has ended' }
      const i = Number.isInteger(page) ? link.index(page) : -1
      if (i < 0) return { error: 'no-such-page', message: `page ${page} is not in the slideshow: it is hidden, outside the show's range, or not a page of this deck` }
      session.goTo(i)
      return undefined
    },
    exit() { if (live()) session.exit() },
    ended: session.ended,
    layer: () => (live() ? session.layer?.() ?? null : null),
    onSummon(listener) {
      if (!live() || !session.onSummon) return () => {}
      return session.onSummon(() => { if (live()) listener() })
    },
  }
}
