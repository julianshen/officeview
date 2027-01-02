/**
 * One finger for the touch selection specs.
 *
 * Chromium: real touch input through the DevTools protocol, so the browser itself decides between scrolling and
 * the page's handlers (`touch-action`, a cancelled touchmove). Other engines have no such input in Playwright: there
 * the finger is the pointer events a touch produces, dispatched in the page. That exercises the viewer's handling,
 * not the engine's scrolling, and it is Playwright's WebKit build, never Safari or a device.
 */
import type { CDPSession, Page } from '@playwright/test'

export interface Finger {
  /** True when the browser's own touch pipeline is driven (scrolling is the engine's). */
  native: boolean
  down(x: number, y: number): Promise<void>
  move(x: number, y: number, steps?: number): Promise<void>
  up(): Promise<void>
  /** Press and hold without moving, past the viewer's long press. */
  hold(x: number, y: number): Promise<void>
}

const HOLD_MS = 650

export async function finger(page: Page): Promise<Finger> {
  let at = { x: 0, y: 0 }
  const glide = async (x: number, y: number, steps: number, step: (x: number, y: number) => Promise<void>) => {
    const from = at
    for (let i = 1; i <= steps; i++) { await step(from.x + (x - from.x) * i / steps, from.y + (y - from.y) * i / steps); await page.waitForTimeout(16) }
    at = { x, y }
  }
  let cdp: CDPSession | undefined
  // OV_TOUCH_DISPATCHED=1 runs Chromium on the dispatched events too, to check that path without a WebKit build.
  if (!process.env.OV_TOUCH_DISPATCHED) { try { cdp = await page.context().newCDPSession(page) } catch { cdp = undefined } }
  if (cdp) {
    const session = cdp
    const send = (type: 'touchStart' | 'touchMove' | 'touchEnd', x?: number, y?: number) =>
      session.send('Input.dispatchTouchEvent', { type, touchPoints: x === undefined ? [] : [{ x, y: y!, id: 1 }] })
    const f: Finger = {
      native: true,
      down: async (x, y) => { at = { x, y }; await send('touchStart', x, y) },
      move: (x, y, steps = 8) => glide(x, y, steps, (mx, my) => send('touchMove', mx, my).then(() => {})),
      up: async () => { await send('touchEnd') },
      hold: async (x, y) => { await f.down(x, y); await page.waitForTimeout(HOLD_MS) },
    }
    return f
  }
  const fire = (type: string, x: number, y: number) => page.evaluate(([type, x, y]) => {
    const w = window as unknown as { __finger?: Element | null }
    if (type === 'pointerdown') w.__finger = document.elementFromPoint(x as number, y as number)
    const target = w.__finger
    if (!target) throw new Error('no element under the finger')
    target.dispatchEvent(new PointerEvent(type as string, { pointerId: 41, pointerType: 'touch', isPrimary: true, button: 0, buttons: type === 'pointerup' ? 0 : 1, clientX: x as number, clientY: y as number, bubbles: true, cancelable: true, composed: true }))
    if (type === 'pointerup') { target.dispatchEvent(new MouseEvent('click', { clientX: x as number, clientY: y as number, bubbles: true, cancelable: true, detail: 1 })); w.__finger = null }
  }, [type, x, y] as const)
  const f: Finger = {
    native: false,
    down: async (x, y) => { at = { x, y }; await fire('pointerdown', x, y) },
    move: (x, y, steps = 8) => glide(x, y, steps, (mx, my) => fire('pointermove', mx, my)),
    up: () => fire('pointerup', at.x, at.y),
    hold: async (x, y) => { await f.down(x, y); await page.waitForTimeout(HOLD_MS) },
  }
  return f
}
