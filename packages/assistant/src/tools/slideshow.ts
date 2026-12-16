import type { ViewerController, ViewerError, ViewerShow } from 'officeview'
import { DOCUMENT_CHANGED, describeFailure, halted, readMember, stale, withController } from '../errors'
import type { ToolContext } from '../run'
import type { ToolError, ToolInputs } from '../types'
import { noSuchSlide } from './messages'

const EXIT_WAIT_MS = 2000
const APPEAR_POLL_MS = 50
const APPEAR_POLLS = 20
const SHOW_POLL_MS = 250
const PERSON_ACTS = new Set(['gesture-required', 'cancelled'])
const TIMED_OUT = Symbol('timed-out')

const NOT_PRESENTING: ToolError = {
  error: 'not-presenting',
  message: 'No slideshow is running. Use action "start" first, or ask the person to press Present.',
}

function needsUser(message: string): ToolError {
  return { error: 'needs-user', message }
}

function pressPresent(prefix: string): ToolError {
  return needsUser(`${prefix} Ask the person to press Present on the toolbar, then try again.`)
}

function withTimeout<T>(promise: Promise<T>, ms: number): Promise<T | typeof TIMED_OUT> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => resolve(TIMED_OUT), ms)
    promise.then(
      (value) => {
        clearTimeout(timer)
        resolve(value)
      },
      (failure) => {
        clearTimeout(timer)
        reject(failure)
      },
    )
  })
}

/** `closed` resolves when `signal` aborts; `cancel` removes the listener. Without a signal it never resolves. */
function closedOf(signal: AbortSignal | undefined): { closed: Promise<{ closed: true }>; cancel(): void } {
  let cancel: () => void = () => undefined
  const closed = new Promise<{ closed: true }>((resolve) => {
    if (!signal) return
    if (signal.aborted) {
      resolve({ closed: true })
      return
    }
    const onAbort = () => resolve({ closed: true })
    signal.addEventListener('abort', onAbort, { once: true })
    cancel = () => signal.removeEventListener('abort', onAbort)
  })
  return { closed, cancel }
}

function pause(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms))
}

async function hasEnded(show: ViewerShow): Promise<boolean> {
  return Promise.race([show.ended.then(() => true, () => true), Promise.resolve().then(() => false)])
}

async function runningShow(controller: ViewerController): Promise<ViewerShow | null> {
  const show = controller.slideshow()
  return show && !(await hasEnded(show)) ? show : null
}

async function step(ctx: ToolContext, controller: ViewerController, count: number, slide: number | undefined, move: (show: ViewerShow) => ViewerError | undefined | void): Promise<unknown> {
  const show = await runningShow(controller)
  const stop = halted(ctx)
  if (stop) return stop
  if (!show) return NOT_PRESENTING
  const refused = move(show)
  if (refused) {
    if (refused.error === 'not-ready') return NOT_PRESENTING
    return refused.error === 'no-such-page' && slide !== undefined ? noSuchSlide(refused, slide, count) : refused
  }
  if (await hasEnded(show)) return { presenting: false }
  return { slide: show.page + 1, presenting: true }
}

async function exit(ctx: ToolContext, controller: ViewerController): Promise<unknown> {
  const show = await runningShow(controller)
  const stop = halted(ctx)
  if (stop) return stop
  if (!show) return NOT_PRESENTING
  show.exit()
  const ended = await withTimeout(show.ended.then(() => true, () => true), EXIT_WAIT_MS)
  if (ended === TIMED_OUT) {
    return { error: 'not-ready', message: 'The slideshow has not finished closing yet. Check again in a moment.', retry: true }
  }
  return { presenting: false }
}

function hookFailure(failure: unknown, slide: number | undefined): ToolError {
  const code = typeof failure === 'object' && failure !== null ? readMember(failure, 'code') : undefined
  const message = describeFailure(failure)
  if (code === 'invalid-slide') {
    const which = slide === undefined ? 'that slide' : `slide ${slide}`
    return { error: 'no-such-page', message: `${which} cannot be shown: it is hidden or not a slide of this deck.` }
  }
  if (typeof code === 'string' && !PERSON_ACTS.has(code)) return { error: code, message }
  return needsUser(message)
}

/**
 * Looks for a running show on `controller` every SHOW_POLL_MS, until one appears (`found` resolves with its 1-based
 * slide) or `stop()` is called.
 */
function watchForShow(controller: ViewerController): { found: Promise<number>; stop(): void } {
  let stopped = false
  let timer: ReturnType<typeof setTimeout> | undefined
  const found = new Promise<number>((resolve) => {
    const tick = () => {
      timer = undefined
      runningShow(controller).then(
        (show) => {
          if (stopped) return
          if (show) resolve(show.page + 1)
          else timer = setTimeout(tick, SHOW_POLL_MS)
        },
        () => {
          if (!stopped) timer = setTimeout(tick, SHOW_POLL_MS)
        },
      )
    }
    timer = setTimeout(tick, SHOW_POLL_MS)
  })
  return {
    found,
    stop() {
      stopped = true
      if (timer !== undefined) clearTimeout(timer)
    },
  }
}

async function showAppears(ctx: ToolContext): Promise<unknown> {
  return withController(ctx, async (bound) => {
    for (let poll = 0; poll <= APPEAR_POLLS; poll += 1) {
      const show = await runningShow(bound)
      const stop = halted(ctx)
      if (stop) return stop
      if (show) return { slide: show.page + 1, presenting: true }
      if (poll < APPEAR_POLLS) await pause(APPEAR_POLL_MS)
    }
    return pressPresent('The slideshow did not start.')
  })
}

async function start(ctx: ToolContext, controller: ViewerController, count: number, slide: number | undefined): Promise<unknown> {
  const running = await runningShow(controller)
  const stop = halted(ctx)
  if (stop) return stop
  if (running) return { slide: running.page + 1, presenting: true, already: true }
  if (slide !== undefined && slide > count) {
    return { error: 'no-such-page', message: `The deck has ${count} slides, so there is no slide ${slide}.` }
  }
  const request = ctx.options.requestSlideshow
  if (!request) return pressPresent('This page cannot start a slideshow by itself.')
  const abort = new AbortController()
  const asked = new Promise<unknown>((resolve) => resolve(request(slide === undefined ? { signal: abort.signal } : { from: slide - 1, signal: abort.signal })))
  const watch = watchForShow(controller)
  const change = ctx.binding?.waitForChange()
  const swapped = change ? change.changed.then(() => ({ swapped: true as const })) : new Promise<never>(() => undefined)
  const closing = closedOf(ctx.closed)
  let outcome: { hook: unknown } | { shown: number } | { swapped: true } | { closed: true } | typeof TIMED_OUT
  try {
    outcome = await withTimeout(
      Promise.race([asked.then((hook) => ({ hook })), watch.found.then((shown) => ({ shown })), swapped, closing.closed]),
      ctx.limits.slideshowStartMs,
    )
  } catch (failure) {
    if (stale(ctx)) {
      abort.abort()
      return DOCUMENT_CHANGED
    }
    return hookFailure(failure, slide)
  } finally {
    watch.stop()
    change?.cancel()
    closing.cancel()
  }
  if (outcome !== TIMED_OUT && 'closed' in outcome) {
    abort.abort()
    return needsUser('These document tools were closed while waiting for the person to start the slideshow.')
  }
  if (outcome !== TIMED_OUT && 'swapped' in outcome) {
    abort.abort()
    return DOCUMENT_CHANGED
  }
  if (outcome === TIMED_OUT) {
    abort.abort()
    return pressPresent(`Nobody started the slideshow within ${Math.round(ctx.limits.slideshowStartMs / 1000)} seconds.`)
  }
  if ('shown' in outcome) {
    abort.abort()
    return { slide: outcome.shown, presenting: true }
  }
  if (stale(ctx)) {
    abort.abort()
    return DOCUMENT_CHANGED
  }
  if (ctx.closed?.aborted) {
    abort.abort()
    return needsUser('These document tools were closed while waiting for the person to start the slideshow.')
  }
  if (outcome.hook !== 'started') return pressPresent('The person did not start the slideshow.')
  return showAppears(ctx)
}

export function slideshow(ctx: ToolContext, input: ToolInputs['slideshow']): Promise<unknown> {
  return withController(ctx, async (controller) => {
    const outline = await controller.outline()
    const stop = halted(ctx)
    if (stop) return stop
    if ('error' in outline) return outline
    if (outline.kind !== 'slides') {
      return { error: 'not-a-presentation', message: 'This document is not a presentation, so it has no slideshow.' }
    }
    switch (input.action) {
      case 'start':
        return start(ctx, controller, outline.count, input.slide)
      case 'exit':
        return exit(ctx, controller)
      case 'go_to':
        return step(ctx, controller, outline.count, input.slide, (show) => show.goTo((input.slide as number) - 1))
      case 'next':
        return step(ctx, controller, outline.count, undefined, (show) => show.next())
      default:
        return step(ctx, controller, outline.count, undefined, (show) => show.previous())
    }
  })
}
