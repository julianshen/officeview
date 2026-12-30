import { useEffect, useRef, useState, type CSSProperties, type ReactElement } from 'react'
import { logicalToViewport, type ViewportSize } from '../../../xlsx/view/scrollWindow'
import { clipBoxToPaneRegion, paneRegionClips, paneRegionKind } from '../../../xlsx/view/frozenPanes'
import type { ScrollWindow } from '../../../xlsx/view/contracts'
import { focusRing } from '../../ui/kit'
import { bottomLimit, paperHit } from './paperHit'
import { usePivotText } from './usePivotText'
import { PX_PER_PT } from '../../../xlsx/pivots/index'
import { slicerLayout } from '../../../xlsx/pivots/slicers/paint'
import type { Box, SlicerModel } from '../../../xlsx/pivots/slicers/model'
import type { SlicerController } from '../../../xlsx/pivots/slicers/controller'

export interface SlicerLayerProps {
  model: SlicerModel
  /** Worksheet-logical CSS pixels, the same anchored box the canvas painter uses. */
  box: Box
  window: ScrollWindow
  viewport: ViewportSize
  controller: SlicerController
  invoker?: HTMLElement
}

/** The Multi-Select and Clear Filter buttons: bordered like the items, in the paper context's fixed colours. Overflow
 * stays visible for Clear Filter's coarse-pointer hit area (its ::after); the label span keeps the ellipsis. */
const headerButtonStyle: CSSProperties = { border: '1px solid #8a8886', borderRadius: 'var(--ov-radius-item)', background: '#f3f2f1', color: '#242424', overflow: 'visible' }
const headerLabelStyle: CSSProperties = { display: 'block', overflow: 'hidden', whiteSpace: 'nowrap', textOverflow: 'ellipsis' }
/** The paper's focus ring colour (4.83:1 on white) in both themes: every focusRing inside the layer resolves to it. */
const paperRing = { '--ov-color-ring': '#71717a' } as CSSProperties
/** An item's ring is drawn inside its box, so the layer's overflow clip cannot cut it at the viewport edge. */
const itemFocusRing = focusRing.replace('ov:focus-visible:outline-offset-2', 'ov:focus-visible:-outline-offset-2')
const buttonStyle: CSSProperties = { position: 'absolute', boxSizing: 'border-box', margin: 0, padding: 0, overflow: 'hidden', font: 'inherit', lineHeight: 'normal', whiteSpace: 'nowrap', textOverflow: 'ellipsis', cursor: 'pointer' }

/** Accessible controls over the canvas-painted slicer. The visible item set is bounded by the drawing's viewport box. */
export function SlicerLayer({ model: savedModel, box, window, viewport, controller, invoker }: SlicerLayerProps): ReactElement | null {
  const [, tick] = useState(0)
  const { t, tag } = usePivotText()
  const root = useRef<HTMLDivElement>(null)
  useEffect(() => controller.subscribe(() => tick(value => value + 1)), [controller])
  const model = controller.model(savedModel.name) ?? savedModel
  const zoom = window.zoom
  const layout = slicerLayout(model, box, PX_PER_PT)
  const clips = paneRegionClips(window.frozen, window.logicalOrigin, zoom, viewport)
  // Worksheet-logical rectangles become viewport boxes clipped to their pane
  // region: a part scrolled under a frozen strip has no target, as on canvas.
  const place = (lx: number, ly: number, lw: number, lh: number) => {
    const at = logicalToViewport(window, { x: lx, y: ly })
    const clipped = clipBoxToPaneRegion(clips, paneRegionKind(window.frozen, lx, ly), { x: at.x, y: at.y, width: lw * zoom, height: lh * zoom })
    if (!clipped) return undefined
    if (clipped.x >= viewport.width || clipped.y >= viewport.height || clipped.x + clipped.width <= 0 || clipped.y + clipped.height <= 0) return undefined
    return clipped
  }
  const visible = layout.items.map(item => {
    const target = place(item.rect.x, item.rect.y, item.rect.width, item.rect.height)
    return target ? { item, box: target } : undefined
  }).filter((entry): entry is { item: (typeof layout.items)[number]; box: { x: number; y: number; width: number; height: number } } => entry !== undefined)
  if (!visible.length) return null
  const allIds = model.allItemIds ?? model.items.map(item => item.id)
  const selectedIds = new Set(model.selectedItemIds ?? model.items.filter(item => item.selected).map(item => item.id))
  // A restricted cache can hide behind an all-selected visible set when
  // showMissing drops no-data items: Clear stays available until everything
  // in the cache, not just everything drawn, is selected.
  const restricted = allIds.some(id => !selectedIds.has(id))
  // The caption sits on the white paper, so it takes the slicer style's caption colour (else the item text's), never
  // the chrome text colour it would otherwise inherit in dark mode.
  const captionColour = model.appearance?.header.text ?? '#242424'
  const captionBox = model.showCaption ? place(box.x + 7 * PX_PER_PT, box.y, Math.max(0, box.width - 120), 19 * PX_PER_PT) : undefined
  // Excel's Display-header toggle removes the whole header chrome: with no
  // caption the items start 4 pt below the top, so the 19 pt buttons would
  // cover first-row items and steal their clicks (PR #60 review 4485611461).
  const multiBox = model.showCaption ? place(Math.max(box.x, box.x + box.width - 112), box.y, 58, 19 * PX_PER_PT) : undefined
  const clearBox = model.showCaption ? place(Math.max(box.x, box.x + box.width - 54), box.y, 48, 19 * PX_PER_PT) : undefined
  // On a coarse pointer Clear Filter's hit area reaches the 44 px target (S3-R9): never left over Multi-Select, never
  // down onto an item below it. Multi-Select is always disabled, so it has none.
  const clearHit = clearBox && paperHit(clearBox, viewport, {
    left: multiBox ? multiBox.x + multiBox.width : undefined,
    bottom: bottomLimit(clearBox, visible.map(entry => entry.box)),
  })
  const invoke = (id: number, event: { ctrlKey?: boolean; metaKey?: boolean; shiftKey?: boolean }) => {
    if (event.ctrlKey || event.metaKey || event.shiftKey) {
      controller.toggleMultiSelect(model.name, true)
      return
    }
    const selected = model.selectedItemIds ?? model.items.filter(item => item.selected).map(item => item.id)
    const allSelected = (model.allItemIds ?? []).length > 0 && selected.length === model.allItemIds!.length
    const next = allSelected ? [id] : selected.includes(id) ? selected.filter(itemId => itemId !== id) : [...selected, id]
    void controller.applySlicer(model.name, next, new AbortController().signal)
  }
  const focusOffset = (from: HTMLButtonElement, offset: number) => {
    const buttons = [...(root.current?.querySelectorAll<HTMLButtonElement>('[data-slicer-item]') ?? [])]
    if (!buttons.length) return
    const next = Math.max(0, Math.min(buttons.length - 1, buttons.indexOf(from) + offset))
    buttons[next]?.focus()
  }
  return <div ref={root} role="group" lang={tag} aria-label={t('pivot.slicer', { name: model.caption ?? model.name })} data-officeview-ui="slicer-layer" data-slicer-name={model.name}
    style={{ position: 'absolute', left: 0, top: 0, width: viewport.width, height: viewport.height, overflow: 'hidden', pointerEvents: 'none', ...paperRing }}>
    {visible.map(({ item: placed, box: target }) => {
      const item = model.items[placed.index]!
      const paint = model.appearance?.items[placed.state]
      const name = t(item.selected ? item.noData ? 'pivot.itemOnEmpty' : 'pivot.itemOn' : item.noData ? 'pivot.itemOffEmpty' : 'pivot.itemOff', { name: item.label || t('pivot.blank') })
      return <button key={item.id} type="button" className={itemFocusRing} data-slicer-item="" tabIndex={-1} aria-label={name} aria-pressed={item.selected} disabled={item.noData}
        onClick={event => invoke(item.id, event)}
        onKeyDown={event => {
          if (event.key === 'ArrowDown' || event.key === 'ArrowRight') { event.preventDefault(); focusOffset(event.currentTarget, 1) }
          else if (event.key === 'ArrowUp' || event.key === 'ArrowLeft') { event.preventDefault(); focusOffset(event.currentTarget, -1) }
          else if (event.key === 'Home') { event.preventDefault(); root.current?.querySelector<HTMLButtonElement>('[data-slicer-item]')?.focus() }
          else if (event.key === 'End') { event.preventDefault(); const buttons = root.current?.querySelectorAll<HTMLButtonElement>('[data-slicer-item]'); buttons?.item(buttons.length - 1).focus() }
          else if (event.key === 'Escape') {
            event.preventDefault()
            const grid = invoker ?? root.current?.closest('[data-officeview-sheet-pane]')?.querySelector<HTMLElement>('[role="grid"]')
            grid?.focus()
          }
          else if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); invoke(item.id, event) }
        }}
        style={{ ...buttonStyle, left: target.x, top: target.y, width: target.width, height: target.height, border: `1px solid ${paint?.border ?? '#8a8886'}`, borderRadius: 3,
          background: paint?.fill ?? (item.selected ? 'var(--ov-accent)' : '#f3f2f1'), color: paint?.text ?? (item.selected ? '#ffffff' : '#242424'), fontWeight: paint?.bold ? 700 : 400, pointerEvents: 'auto' }} />
    })}
    {visible.map(({ item: placed }) => {
      const item = model.items[placed.index]!
      const label = place(placed.text.x, placed.rect.y, Math.max(0, placed.rect.width - 12 * PX_PER_PT), placed.rect.height)
      if (!label) return null
      return <span key={`label:${item.id}`} aria-hidden="true" lang={item.label ? tag && '' : undefined} style={{ position: 'absolute', left: label.x,
        top: label.y, width: label.width, height: label.height,
        lineHeight: `${placed.rect.height * zoom}px`, overflow: 'hidden', whiteSpace: 'nowrap', textOverflow: 'ellipsis', pointerEvents: 'none', color: model.appearance?.items[placed.state].text ?? '#242424' }}>{item.label || t('pivot.blank')}</span>
    })}
    {captionBox && <span aria-hidden="true" lang={tag && ''} style={{ position: 'absolute', left: captionBox.x, top: captionBox.y, height: captionBox.height,
      lineHeight: `${19 * PX_PER_PT * zoom}px`, maxWidth: captionBox.width, overflow: 'hidden', whiteSpace: 'nowrap', textOverflow: 'ellipsis', pointerEvents: 'none', fontWeight: 700, color: captionColour }}>{model.caption ?? model.name}</span>}
    {multiBox && <button type="button" className={focusRing} disabled aria-label={t('pivot.multiOff')} aria-pressed={controller.multiSelect(model.name)} title={t('pivot.multiHint')}
      style={{ ...buttonStyle, left: multiBox.x, top: multiBox.y, width: multiBox.width, height: multiBox.height, pointerEvents: 'auto', ...headerButtonStyle }}><span style={headerLabelStyle}>{t('pivot.multi')}</span></button>}
    {clearBox && <button type="button" className={focusRing} data-ov-paper-hit="" aria-label={t('pivot.clearFilter')} disabled={!restricted}
      onClick={() => void controller.clearSlicer(model.name, new AbortController().signal)}
      style={{ ...buttonStyle, left: clearBox.x, top: clearBox.y, width: clearBox.width, height: clearBox.height, pointerEvents: 'auto', ...headerButtonStyle, ...clearHit }}><span style={headerLabelStyle}>{t('pivot.clearFilter')}</span></button>}
  </div>
}
