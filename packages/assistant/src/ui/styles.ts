import { useEffect, useLayoutEffect, useState } from 'react'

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
@media (pointer: coarse) {
  .ov-assistant .ov-assistant-button {
    min-height: 44px;
    min-width: 44px;
  }
}
@media (prefers-reduced-motion: no-preference) {
  .ov-assistant .ov-assistant-pencil-badge[data-ov-assistant-motion] {
    animation: ov-assistant-pulse 1.2s ease-in-out infinite;
  }
}
@keyframes ov-assistant-pulse {
  0%, 100% { opacity: 1; }
  50% { opacity: .35; }
}
`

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
