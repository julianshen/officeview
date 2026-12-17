import { useEffect, useLayoutEffect, useState } from 'react'

/**
 * The colours the pencil draws with that depend on the theme. The barrel stays yellow in the dark theme (a slightly
 * deeper yellow, not the viewer's find highlight, which turns olive there). The face ink is dark on the barrel in both.
 * The limbs are drawn on the host's surface, so they follow it: dark on a light surface, light on a dark one.
 */
export const PENCIL_PALETTE = {
  ink: '#45392e',
  light: { body: '#f4c84a', limb: '#45392e' },
  dark: { body: '#e8b931', limb: '#e4e4e7' },
} as const

const PENCIL_CSS = `
.ov-assistant {
  --ov-assistant-barrel: ${PENCIL_PALETTE.light.body};
  --ov-assistant-limb-default: ${PENCIL_PALETTE.light.limb};
}
.ov-assistant-root .ov-assistant-pencil {
  --ov-assistant-barrel: inherit;
  --ov-assistant-limb-default: inherit;
}
.ov-assistant-root[data-ov-theme=dark] {
  --ov-assistant-barrel: ${PENCIL_PALETTE.dark.body};
  --ov-assistant-limb-default: ${PENCIL_PALETTE.dark.limb};
}
@media (prefers-color-scheme: dark) {
  .ov-assistant-root[data-ov-theme=system] {
    --ov-assistant-barrel: ${PENCIL_PALETTE.dark.body};
    --ov-assistant-limb-default: ${PENCIL_PALETTE.dark.limb};
  }
}
.ov-assistant .ov-pencil {
  --body: var(--ov-assistant-body, var(--ov-assistant-barrel, ${PENCIL_PALETTE.light.body}));
  --ink: var(--ov-assistant-ink, ${PENCIL_PALETTE.ink});
  --limb: var(--ov-assistant-limb, var(--ov-assistant-limb-default, ${PENCIL_PALETTE.light.limb}));
  --tip: var(--ov-assistant-tip, #39332e);
  --wood: var(--ov-assistant-wood, #e8a95e);
  --eraser: var(--ov-assistant-eraser, #e88991);
  --metal: var(--ov-assistant-metal, #b9c0c5);
  --glove: var(--ov-assistant-glove, #ffffff);
  --accent: var(--ov-assistant-accent, var(--ov-color-accent, #0f6cbd));
  --halo: var(--ov-color-surface, #ffffff);
  display: block;
  overflow: visible;
}
.ov-assistant .ov-pencil .shaft { fill: var(--body); stroke: var(--ink); stroke-width: 1.8; }
.ov-assistant .ov-pencil .wood { fill: var(--wood); }
.ov-assistant .ov-pencil .graphite { fill: var(--tip); }
.ov-assistant .ov-pencil .ferrule { fill: var(--metal); stroke: var(--ink); stroke-width: 1.5; }
.ov-assistant .ov-pencil .eraser { fill: var(--eraser); stroke: var(--ink); stroke-width: 1.6; }
.ov-assistant .ov-pencil .arms { fill: var(--glove); stroke: var(--limb); stroke-width: 1.8; stroke-linecap: round; }
.ov-assistant .ov-pencil .eye { fill: var(--ink); }
.ov-assistant .ov-pencil .pupil { fill: var(--glove); }
.ov-assistant .ov-pencil .brow,
.ov-assistant .ov-pencil .mouth,
.ov-assistant .ov-pencil .unsure-mouth,
.ov-assistant .ov-pencil .done-mouth,
.ov-assistant .ov-pencil .question { fill: none; stroke: var(--ink); stroke-linecap: round; stroke-linejoin: round; }
.ov-assistant .ov-pencil .brow { stroke-width: 1.3; }
.ov-assistant .ov-pencil .mouth,
.ov-assistant .ov-pencil .unsure-mouth,
.ov-assistant .ov-pencil .done-mouth { stroke-width: 1.6; }
.ov-assistant .ov-pencil .question { stroke-width: 1.7; }
.ov-assistant .ov-pencil .rays,
.ov-assistant .ov-pencil .scribble,
.ov-assistant .ov-pencil .listen { fill: none; stroke: var(--accent); stroke-width: 1.7; stroke-linecap: round; stroke-linejoin: round; }
.ov-assistant .ov-pencil .thought { fill: var(--accent); }
.ov-assistant .ov-pencil .star { fill: var(--accent); stroke: var(--halo); stroke-width: 1.3; }
.ov-assistant .ov-pencil .bubble { fill: var(--glove); stroke: var(--accent); stroke-width: 1.7; }
.ov-assistant .ov-pencil .pencil-core { transform-box: view-box; transform-origin: 48px 48px; }
.ov-assistant .ov-pencil .pencil-point { transform-box: view-box; }
.ov-assistant .ov-pencil[data-state=listening] .arms { transform: translate(-1px, -1px); }
.ov-assistant .ov-pencil[data-state=listening] .pupil { transform: translateY(-.8px); }
.ov-assistant .ov-pencil[data-state=unsure] .brow { transform: rotate(-12deg); transform-origin: 48px 38px; }
@media (prefers-reduced-motion: no-preference) {
  .ov-assistant .ov-pencil .pencil-point { transition: transform .32s cubic-bezier(.2, .8, .2, 1); }
  .ov-assistant .ov-pencil .arms,
  .ov-assistant .ov-pencil .pupil,
  .ov-assistant .ov-pencil .brow { transition: transform .2s; }
  .ov-assistant .ov-pencil .done-mouth,
  .ov-assistant .ov-pencil .unsure-mouth,
  .ov-assistant .ov-pencil .unsure { animation: ov-assistant-appear .2s ease-out both; }
  .ov-assistant .ov-pencil[data-state=idle] .pencil-core { animation: ov-assistant-rest 9s ease-in-out infinite; }
  .ov-assistant .ov-pencil[data-state=idle] .eyes { animation: ov-assistant-blink 7s steps(1, end) infinite; transform-origin: 48px 43px; }
  .ov-assistant .ov-pencil[data-state=listening] .listen { animation: ov-assistant-pulse 1.4s ease-in-out infinite; }
  .ov-assistant .ov-pencil[data-state=thinking] .thought circle { animation: ov-assistant-thought 1.4s ease-in-out infinite; }
  .ov-assistant .ov-pencil[data-state=thinking] .thought circle:nth-child(2) { animation-delay: .18s; }
  .ov-assistant .ov-pencil[data-state=thinking] .thought circle:nth-child(3) { animation-delay: .36s; }
  .ov-assistant .ov-pencil[data-state=working] .scribble { stroke-dasharray: 24; animation: ov-assistant-scribble 1.1s ease-in-out infinite; }
  .ov-assistant .ov-pencil[data-state=working] .pencil-core { animation: ov-assistant-write .56s ease-in-out infinite alternate; }
  .ov-assistant .ov-pencil[data-state=pointing] .rays { animation: ov-assistant-pulse 1.2s ease-out infinite; }
  .ov-assistant .ov-pencil[data-state=done] .star { transform-origin: 72px 19px; animation: ov-assistant-pop .52s cubic-bezier(.2, .8, .2, 1) both; }
}
@keyframes ov-assistant-appear {
  from { opacity: 0; }
}
@keyframes ov-assistant-rest {
  0%, 82%, 100% { transform: none; }
  86% { transform: rotate(-1.5deg) translateY(-1px); }
  90% { transform: rotate(1deg); }
}
@keyframes ov-assistant-blink {
  0%, 46%, 49%, 100% { transform: scaleY(1); }
  47%, 48% { transform: scaleY(.08); }
}
@keyframes ov-assistant-pulse {
  0%, 100% { opacity: .4; }
  40% { opacity: 1; }
}
@keyframes ov-assistant-thought {
  0%, 100% { opacity: .35; transform: translateY(1px); }
  50% { opacity: 1; transform: translateY(-1px); }
}
@keyframes ov-assistant-write {
  to { transform: rotate(2deg) translate(1px, 1px); }
}
@keyframes ov-assistant-scribble {
  0%, 100% { stroke-dashoffset: 24; }
  55% { stroke-dashoffset: 0; }
}
@keyframes ov-assistant-pop {
  0% { transform: scale(.5) rotate(-18deg); }
  70% { transform: scale(1.12) rotate(5deg); }
  100% { transform: none; }
}
`

/**
 * The assistant's stylesheet. Every rule is scoped under `.ov-assistant`; colours come from the viewer's
 * `--ov-color-*` tokens on the assistant's own theme root, with the light defaults as fallbacks. Control rules use two
 * classes so they win over officeview.css's `[data-ov-theme-root] :is(button, textarea)` reset whatever the order.
 */
export const ASSISTANT_CSS = `
.ov-assistant.ov-assistant-root {
  font-family: var(--ov-font-family, system-ui, -apple-system, "Segoe UI", sans-serif);
  font-size: var(--ov-text-base, 13px);
  color: var(--ov-color-text, #09090b);
  line-height: 1.45;
}
.ov-assistant.ov-assistant-root,
.ov-assistant.ov-assistant-root *,
.ov-assistant.ov-assistant-pencil {
  box-sizing: border-box;
}
.ov-assistant .ov-assistant-launcher,
.ov-assistant .ov-assistant-button,
.ov-assistant .ov-assistant-input {
  font: inherit;
  margin: 0;
  appearance: none;
}
.ov-assistant.ov-assistant-floating {
  position: absolute;
  inset: 0;
  pointer-events: none;
  z-index: 20;
}
.ov-assistant.ov-assistant-docked {
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
}
.ov-assistant .ov-assistant-launcher {
  position: absolute;
  right: 16px;
  bottom: 16px;
  width: 64px;
  height: 64px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  padding: 0;
  border: 1px solid var(--ov-color-border, #e4e4e7);
  border-radius: 50%;
  background: var(--ov-color-surface, #ffffff);
  box-shadow: var(--ov-shadow-popover, 0 10px 30px -10px rgba(0,0,0,.18), 0 2px 6px rgba(0,0,0,.06));
  cursor: pointer;
  pointer-events: auto;
}
.ov-assistant .ov-assistant-launcher:hover {
  background: var(--ov-color-hover, #f4f4f5);
}
.ov-assistant .ov-assistant-popover {
  position: absolute;
  right: 16px;
  bottom: 92px;
  width: min(360px, calc(100% - 32px));
  height: min(520px, 70%);
  pointer-events: auto;
  border: 1px solid var(--ov-color-border, #e4e4e7);
  border-radius: var(--ov-radius-panel, 10px);
  background: var(--ov-color-surface, #ffffff);
  box-shadow: var(--ov-shadow-popover, 0 10px 30px -10px rgba(0,0,0,.18), 0 2px 6px rgba(0,0,0,.06));
  overflow: hidden;
}
.ov-assistant .ov-assistant-panel {
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  background: var(--ov-color-surface, #ffffff);
}
.ov-assistant.ov-assistant-docked .ov-assistant-panel {
  border-left: 1px solid var(--ov-color-border, #e4e4e7);
}
.ov-assistant .ov-assistant-header {
  display: flex;
  align-items: center;
  gap: 8px;
  min-height: 40px;
  padding: 6px 8px 6px 12px;
  border-bottom: 1px solid var(--ov-color-border, #e4e4e7);
  background: var(--ov-color-chrome, #fafafa);
}
.ov-assistant .ov-assistant-title {
  flex: 1;
  margin: 0;
  font-size: var(--ov-text-base, 13px);
  font-weight: var(--ov-font-weight-semibold, 600);
}
.ov-assistant .ov-assistant-log {
  flex: 1;
  min-height: 0;
  overflow-y: auto;
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 12px;
}
.ov-assistant .ov-assistant-user {
  align-self: flex-end;
  max-width: 85%;
  padding: 6px 10px;
  border-radius: var(--ov-radius-panel, 10px);
  background: var(--ov-color-accent, #18181b);
  color: var(--ov-color-on-accent, #fafafa);
  white-space: pre-wrap;
  overflow-wrap: anywhere;
}
.ov-assistant .ov-assistant-reply {
  align-self: stretch;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.ov-assistant .ov-assistant-text {
  margin: 0;
  white-space: pre-wrap;
  overflow-wrap: anywhere;
}
.ov-assistant .ov-assistant-step,
.ov-assistant .ov-assistant-notice {
  display: flex;
  gap: 6px;
  margin: 0;
  font-size: var(--ov-text-sm, 12px);
  color: var(--ov-color-muted, #6b6b74);
  overflow-wrap: anywhere;
}
.ov-assistant .ov-assistant-glyph {
  flex: none;
  width: 1em;
  text-align: center;
}
.ov-assistant .ov-assistant-step[data-outcome=error] .ov-assistant-glyph {
  color: var(--ov-color-error, #dc2626);
}
.ov-assistant .ov-assistant-divider {
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: var(--ov-text-xs, 11px);
  color: var(--ov-color-muted, #6b6b74);
}
.ov-assistant .ov-assistant-divider::before,
.ov-assistant .ov-assistant-divider::after {
  content: "";
  flex: 1;
  border-top: 1px solid var(--ov-color-border, #e4e4e7);
}
.ov-assistant .ov-assistant-prompt {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
  padding: 8px;
  border: 1px solid var(--ov-color-border, #e4e4e7);
  border-radius: var(--ov-radius-control, 6px);
}
.ov-assistant .ov-assistant-prompt-text {
  flex-basis: 100%;
  margin: 0;
}
.ov-assistant .ov-assistant-composer {
  display: flex;
  align-items: flex-end;
  gap: 8px;
  padding: 8px;
  border-top: 1px solid var(--ov-color-border, #e4e4e7);
}
.ov-assistant .ov-assistant-input {
  flex: 1;
  min-height: var(--ov-control-height, 30px);
  max-height: 120px;
  padding: 6px 8px;
  resize: none;
  border: 1px solid var(--ov-color-input, #8b8b93);
  border-radius: var(--ov-radius-control, 6px);
  background: var(--ov-color-field, #ffffff);
  color: var(--ov-color-text, #09090b);
  cursor: text;
}
.ov-assistant .ov-assistant-input::placeholder {
  color: var(--ov-color-muted, #6b6b74);
}
.ov-assistant .ov-assistant-button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: var(--ov-control-height, 30px);
  padding: 0 12px;
  border: 1px solid var(--ov-color-border, #e4e4e7);
  border-radius: var(--ov-radius-control, 6px);
  background: var(--ov-color-field, #ffffff);
  color: var(--ov-color-text, #09090b);
  font-weight: var(--ov-font-weight-medium, 500);
  white-space: nowrap;
  cursor: pointer;
}
.ov-assistant .ov-assistant-button:hover {
  background: var(--ov-color-hover, #f4f4f5);
}
.ov-assistant .ov-assistant-button[data-variant=primary] {
  border-color: transparent;
  background: var(--ov-color-accent, #18181b);
  color: var(--ov-color-on-accent, #fafafa);
}
.ov-assistant .ov-assistant-button[data-variant=primary]:hover {
  opacity: .9;
}
.ov-assistant .ov-assistant-button[data-variant=ghost] {
  border-color: transparent;
  background: transparent;
  padding: 0 8px;
}
.ov-assistant .ov-assistant-button[data-variant=ghost]:hover {
  background: var(--ov-color-hover, #f4f4f5);
}
.ov-assistant .ov-assistant-launcher:focus-visible,
.ov-assistant .ov-assistant-button:focus-visible,
.ov-assistant .ov-assistant-input:focus-visible {
  outline: 2px solid var(--ov-color-ring, #71717a);
  outline-offset: 2px;
}
.ov-assistant .ov-assistant-pencil {
  display: inline-flex;
  flex: none;
}
.ov-assistant.ov-assistant-inshow {
  position: absolute;
  inset: 0;
  pointer-events: none;
}
.ov-assistant .ov-assistant-inshow-pencil {
  position: absolute;
  right: max(16px, env(safe-area-inset-right, 0px));
  bottom: max(16px, env(safe-area-inset-bottom, 0px));
  width: 64px;
  height: 64px;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 0;
  border: 1px solid var(--ov-color-border, #e4e4e7);
  border-radius: 50%;
  background: var(--ov-color-surface, #ffffff);
  box-shadow: var(--ov-shadow-popover, 0 10px 30px -10px rgba(0,0,0,.18), 0 2px 6px rgba(0,0,0,.06));
  cursor: pointer;
  pointer-events: auto;
}
.ov-assistant .ov-assistant-inshow-pencil:focus-visible {
  outline: 2px solid var(--ov-color-ring, #71717a);
  outline-offset: 2px;
}
.ov-assistant .ov-assistant-callout {
  position: absolute;
  right: max(16px, env(safe-area-inset-right, 0px));
  bottom: calc(max(16px, env(safe-area-inset-bottom, 0px)) + 72px);
  width: min(360px, calc(100% - 32px));
  max-height: calc(100% - 120px);
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 6px 8px 8px 12px;
  pointer-events: auto;
  border: 1px solid var(--ov-color-border, #e4e4e7);
  border-radius: var(--ov-radius-panel, 10px);
  background: var(--ov-color-surface, #ffffff);
  box-shadow: var(--ov-shadow-popover, 0 10px 30px -10px rgba(0,0,0,.18), 0 2px 6px rgba(0,0,0,.06));
}
.ov-assistant .ov-assistant-callout-header,
.ov-assistant .ov-assistant-callout-composer {
  display: flex;
  align-items: center;
  gap: 8px;
}
.ov-assistant .ov-assistant-callout-composer {
  align-items: flex-end;
}
.ov-assistant .ov-assistant-callout-latest {
  min-height: 0;
  overflow-y: auto;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.ov-assistant .ov-assistant-callout-latest:empty {
  display: none;
}
@media print {
  .ov-assistant.ov-assistant-inshow {
    display: none;
  }
}
@media (pointer: coarse) {
  .ov-assistant .ov-assistant-button {
    min-height: 44px;
    min-width: 44px;
  }
}
${PENCIL_CSS}`

const COUNT = 'data-ov-assistant-users'

/** How many users of the stylesheet this copy of the package has in each document. */
const liveUsers = new WeakMap<Document, number>()

/**
 * Adds one user of the stylesheet in `doc`. The count lives on the `<style>` element, so every copy of the package
 * loaded into the page shares it. If the element is gone (a host removed it), it is recreated counting the users this
 * copy still has.
 */
export function retainStyles(doc: Document): void {
  const users = (liveUsers.get(doc) ?? 0) + 1
  liveUsers.set(doc, users)
  const existing = doc.head.querySelector('style[data-ov-assistant]')
  if (existing) {
    existing.setAttribute(COUNT, String((Number(existing.getAttribute(COUNT)) || 0) + 1))
    return
  }
  const style = doc.createElement('style')
  style.setAttribute('data-ov-assistant', '')
  style.setAttribute(COUNT, String(users))
  style.textContent = ASSISTANT_CSS
  doc.head.appendChild(style)
}

/** Removes one user from the current element's count; the element goes when its count reaches 0. */
export function releaseStyles(doc: Document): void {
  const users = (liveUsers.get(doc) ?? 0) - 1
  if (users > 0) liveUsers.set(doc, users)
  else liveUsers.delete(doc)
  const existing = doc.head.querySelector('style[data-ov-assistant]')
  if (!existing) return
  const left = (Number(existing.getAttribute(COUNT)) || 1) - 1
  if (left > 0) existing.setAttribute(COUNT, String(left))
  else existing.remove()
}

/** A layout effect in the browser (styles land before paint), a plain effect where there is no DOM. */
export const useClientLayoutEffect: typeof useLayoutEffect = typeof document === 'undefined' ? useEffect : useLayoutEffect

/** Keeps the stylesheet in the element's document while the calling component is mounted. */
export function useAssistantStyles(node: { readonly current: Element | null }): void {
  useClientLayoutEffect(() => {
    const doc = node.current?.ownerDocument
    if (!doc) return undefined
    retainStyles(doc)
    return () => releaseStyles(doc)
  }, [node])
}

const REDUCE = '(prefers-reduced-motion: reduce)'

/** True until the browser says motion is allowed: the server and the first client render show stills. */
export function useReducedMotion(): boolean {
  const [reduced, setReduced] = useState(true)
  useEffect(() => {
    const match = typeof matchMedia === 'function' ? matchMedia : undefined
    if (!match) {
      setReduced(false)
      return undefined
    }
    const query = match(REDUCE)
    const update = () => setReduced(query.matches)
    update()
    if (typeof query.addEventListener === 'function') {
      query.addEventListener('change', update)
      return () => query.removeEventListener('change', update)
    }
    query.addListener?.(update)
    return () => query.removeListener?.(update)
  }, [])
  return reduced
}
