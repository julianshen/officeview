import { pivot } from '../../../i18n/en/pivot'
import { useContext, useEffect, useRef, useState, type CSSProperties, type KeyboardEvent as ReactKeyboardEvent, type ReactElement } from 'react'
import { logicalToViewport, type ViewportSize } from '../../../xlsx/view/scrollWindow'
import { clipBoxToPaneRegion, paneRegionClips, paneRegionKind } from '../../../xlsx/view/frozenPanes'
import type { ScrollWindow } from '../../../xlsx/view/contracts'
import { TextContext } from '../../../i18n/react'
import { focusRing } from '../../ui/kit'
import { bottomLimit, paperHit } from './paperHit'
import { usePivotText } from './usePivotText'
import { PX_PER_PT } from '../../../xlsx/pivots/index'
import { timelineLayout } from '../../../xlsx/pivots/slicers/paint'
import type { Box, TimelineLevel, TimelineModel } from '../../../xlsx/pivots/slicers/model'
import type { TimelineController } from '../../../xlsx/pivots/slicers/controller'

export interface TimelineLayerProps {
  model: TimelineModel
  box: Box
  window: ScrollWindow
  viewport: ViewportSize
  controller: TimelineController
  invoker?: HTMLElement
}

const hiddenButton: CSSProperties = { position: 'absolute', boxSizing: 'border-box', margin: 0, padding: 0, border: 0, background: 'transparent', color: 'transparent', overflow: 'hidden', cursor: 'pointer', pointerEvents: 'auto' }
/** The paper's focus ring colour (4.83:1 on white) in both themes: every focusRing inside the layer resolves to it. */
const paperRing = { '--ov-color-ring': '#71717a' } as CSSProperties
const levels: readonly TimelineLevel[] = ['years', 'quarters', 'months', 'days']
const periodName = (period: { label: string; group?: string }): string => [period.label, period.group].filter(Boolean).join(' ')

/** Accessible, bounded hit targets over the canvas-painted timeline. Unmeasured drag and scroll stay disabled by S5-C. */
export function TimelineLayer({ model: savedModel, box, window, viewport, controller, invoker }: TimelineLayerProps): ReactElement | null {
  const [, tick] = useState(0)
  const { t, tag } = usePivotText()
  const root = useRef<HTMLDivElement>(null)
  const levelPicker = useRef<HTMLSelectElement>(null), clearButton = useRef<HTMLButtonElement>(null)
  const active = useRef(0), anchor = useRef<number | null>(null), draftEnd = useRef<number | null>(null)
  const pointerStart = useRef<number | null>(null), pointerDragged = useRef(false), ignoreClick = useRef(false)
  // What the range being chosen is, worded as it renders.
  const [draft, setDraft] = useState<{ from: string; to?: string } | 'canceled' | null>(null)
  const draftLabel = !draft ? '' : draft === 'canceled' ? t('pivot.rangeCanceled') : draft.to === undefined ? t('pivot.rangeStart', { name: draft.from }) : t('pivot.draftRange', { from: draft.from, to: draft.to })
  useEffect(() => controller.subscribe(() => tick(value => value + 1)), [controller])
  const model = controller.model(savedModel.name) ?? savedModel
  const zoom = window.zoom
  const source = useContext(TextContext)
  const layout = timelineLayout(model, box, PX_PER_PT, source?.drawn?.(source.over))
  const clips = paneRegionClips(window.frozen, window.logicalOrigin, zoom, viewport)
  const barAt = logicalToViewport(window, { x: layout.bar.x, y: layout.bar.y })
  const barBox = { x: barAt.x, y: barAt.y, width: layout.bar.width * zoom, height: layout.bar.height * zoom }
  // Worksheet-logical rectangles become viewport boxes clipped to the painted
  // bar (for periods: the layout keeps one lookahead period the canvas clips)
  // and to their pane region (parts scrolled under a frozen strip stay hidden).
  const place = (lx: number, ly: number, lw: number, lh: number, clipBar: boolean) => {
    const at = logicalToViewport(window, { x: lx, y: ly })
    let rect = { x: at.x, y: at.y, width: lw * zoom, height: lh * zoom }
    if (clipBar) {
      const x0 = Math.max(rect.x, barBox.x), y0 = Math.max(rect.y, barBox.y)
      const x1 = Math.min(rect.x + rect.width, barBox.x + barBox.width), y1 = Math.min(rect.y + rect.height, barBox.y + barBox.height)
      if (x1 <= x0 || y1 <= y0) return undefined
      rect = { x: x0, y: y0, width: x1 - x0, height: y1 - y0 }
    }
    const clipped = clipBoxToPaneRegion(clips, paneRegionKind(window.frozen, lx, ly), rect)
    if (!clipped) return undefined
    if (clipped.x >= viewport.width || clipped.y >= viewport.height || clipped.x + clipped.width <= 0 || clipped.y + clipped.height <= 0) return undefined
    return clipped
  }
  const periods = layout.periods.map(period => {
    const rect = place(period.x, layout.bar.y, period.width, layout.bar.height, true)
    if (!rect) return undefined
    return { start: period.start, index: period.index, selected: period.selected, name: periodName(period), rect }
  }).filter((entry): entry is { start: number; index: number; selected: boolean; name: string; rect: { x: number; y: number; width: number; height: number } } => entry !== undefined)
  if (!periods.length) return null
  // The picker hides the painted label. Chinese, Japanese and Korean characters reach below the baseline.
  const levelBox = layout.level ? place(layout.level.right - 76, layout.level.baseline - 20, 76, /[^\x00-\u024f]/.test(layout.level.text) ? 24 : 20, false) : undefined
  // In a language, Clear stands beside the picker: over it, it would hide a level that is one character long.
  const clearX = box.x + Math.max(6, box.width - 138)
  const clearBox = place(source?.tag && layout.level ? Math.max(box.x + 6, Math.min(clearX, layout.level.right - 76 - 62 - 2)) : clearX, box.y + 30, 62, 24, false)
  // On a coarse pointer the two header controls reach the 44 px target (S3-R9), never down onto a period. Clear is
  // drawn over the select's left edge, so where they share a row Clear's hit area stops at the select's left edge.
  const periodRects = periods.map(period => period.rect)
  const levelHit = levelBox && paperHit(levelBox, viewport, { bottom: bottomLimit(levelBox, periodRects) })
  const clearHit = clearBox && paperHit(clearBox, viewport, {
    bottom: bottomLimit(clearBox, periodRects),
    right: levelBox && clearBox.y < levelBox.y + levelBox.height && levelBox.y < clearBox.y + clearBox.height ? levelBox.x : undefined,
  })
  const trackBox = layout.track ? place(layout.track.x, layout.track.y, layout.track.width, layout.track.height, false) : undefined
  const visibleIndex = (index: number) => Math.max(0, Math.min(periods.length - 1, index))
  const caption = model.caption ?? model.name
  const noDrag = () => {
    root.current?.setAttribute('aria-label', t('pivot.timelineSays', { name: caption, text: t('pivot.timelineNoDrag') }))
    controller.report(pivot['pivot.timelineNoDrag'])
  }
  const commitRange = (a: number, b: number) => {
    const first = periods[visibleIndex(Math.min(a, b))]!, last = periods[visibleIndex(Math.max(a, b))]!
    void controller.selectTimeline(model.name, first.start, last.start, new AbortController().signal)
    anchor.current = null; draftEnd.current = null; setDraft(null)
  }
  const selectLevel = (level: TimelineLevel) => { void controller.setTimelineLevel(model.name, level, new AbortController().signal) }
  const pointIndex = (event: { target: EventTarget | null }) => {
    const button = event.target instanceof Element ? event.target.closest<HTMLButtonElement>('[data-timeline-index]') : null
    const index = button?.dataset.timelineIndex
    return index === undefined ? undefined : Number(index)
  }
  const focusGrid = () => (invoker ?? root.current?.closest('[data-officeview-sheet-pane]')?.querySelector<HTMLElement>('[role="grid"]'))?.focus()
  const lastPeriod = () => root.current?.querySelector<HTMLButtonElement>(`[data-timeline-index="${periods.length - 1}"]`)?.focus()
  const onPeriodTab = (event: ReactKeyboardEvent<HTMLButtonElement>) => {
    if (event.key !== 'Tab') return
    event.preventDefault()
    if (event.shiftKey) { focusGrid(); return }
    if (levelPicker.current) levelPicker.current.focus()
    else if (clearButton.current) clearButton.current.focus()
    else focusGrid()
  }
  const styleAt = (rect: { x: number; y: number; width: number; height: number }): CSSProperties => ({ ...hiddenButton, left: rect.x, top: rect.y, width: Math.max(0, rect.width), height: Math.max(0, rect.height) })
  const periodStart = (period: typeof periods[number]) => period.start
  return <div ref={root} role="group" lang={tag} aria-label={t('pivot.timeline', { name: caption })} data-officeview-ui="timeline-layer" data-timeline-name={model.name}
    style={{ position: 'absolute', left: 0, top: 0, width: viewport.width, height: viewport.height, overflow: 'hidden', pointerEvents: 'none', ...paperRing }}
    onPointerDown={event => { pointerStart.current = pointIndex(event) ?? null; pointerDragged.current = false }}
    onPointerMove={event => { const index = pointIndex(event); if (pointerStart.current !== null && index !== undefined && index !== pointerStart.current) pointerDragged.current = true }}
    onPointerUp={() => {
      if (pointerDragged.current) { ignoreClick.current = true; noDrag() }
      pointerStart.current = null; pointerDragged.current = false
    }}
    onPointerCancel={() => { pointerStart.current = null; pointerDragged.current = false; ignoreClick.current = true; noDrag() }}>
    {periods.map((period, visibleAt) => {
      const committed = period.selected
      const drafted = anchor.current !== null && draftEnd.current !== null && visibleAt >= Math.min(anchor.current, draftEnd.current) && visibleAt <= Math.max(anchor.current, draftEnd.current)
      return <button key={`${period.start}:${period.index}`} type="button" data-timeline-index={visibleAt} tabIndex={-1} aria-label={t('pivot.selectPeriod', { name: period.name })}
        aria-pressed={committed} data-range-draft={drafted || undefined} style={styleAt(period.rect)}
        onFocus={() => { active.current = visibleAt }}
        onClick={() => {
          if (ignoreClick.current) { ignoreClick.current = false; return }
          active.current = visibleAt
          if (anchor.current !== null) commitRange(anchor.current, visibleAt)
          else void controller.selectTimeline(model.name, periodStart(period), periodStart(period), new AbortController().signal)
        }}
        onKeyDown={event => {
          if (event.key === 'Tab') onPeriodTab(event)
          else if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
            event.preventDefault()
            const direction = event.key === 'ArrowRight' ? 1 : -1
            active.current = visibleIndex(visibleAt + direction)
            if (event.shiftKey) {
              if (anchor.current === null) anchor.current = visibleAt
              draftEnd.current = active.current
              setDraft({ from: periods[Math.min(anchor.current, active.current)]!.name, to: periods[Math.max(anchor.current, active.current)]!.name })
              root.current?.querySelector<HTMLButtonElement>(`[data-timeline-index="${active.current}"]`)?.focus()
            } else {
              root.current?.querySelector<HTMLButtonElement>(`[data-timeline-index="${active.current}"]`)?.focus()
            }
          } else if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault()
            if (anchor.current === null) { anchor.current = visibleAt; draftEnd.current = visibleAt; setDraft({ from: period.name }) }
            else if (draftEnd.current !== null) commitRange(anchor.current, draftEnd.current)
            else { anchor.current = visibleAt; draftEnd.current = visibleAt; setDraft({ from: period.name }) }
          } else if (event.key === 'Escape') {
            if (anchor.current !== null) { event.preventDefault(); anchor.current = null; draftEnd.current = null; setDraft('canceled') }
            else focusGrid()
          }
        }} />
    })}
    {model.show?.timeLevel !== false && levelBox && <>
    <span aria-hidden="true" data-ov-paper-box="" className="ov:coarse:select-chevron" style={{ position: 'absolute', left: levelBox.x, top: levelBox.y, width: levelBox.width, height: levelBox.height, pointerEvents: 'none' }} />
    <select ref={levelPicker} className={`ov:select-chevron ${focusRing}`} tabIndex={-1} data-ov-paper-select="" aria-label={t('pivot.timelineLevel')} value={model.level} onChange={event => selectLevel(event.currentTarget.value as TimelineLevel)}
      onKeyDown={event => {
        if (event.key === 'Tab') { event.preventDefault(); if (event.shiftKey) lastPeriod(); else if (clearButton.current) clearButton.current.focus(); else focusGrid() }
        else if (event.key === 'Escape') { event.preventDefault(); focusGrid() }
      }}
      style={{ position: 'absolute', left: levelBox.x, top: levelBox.y, width: levelBox.width, height: levelBox.height, '--ov-w': `${levelBox.width}px`, '--ov-h': `${levelBox.height}px`, pointerEvents: 'auto', ...levelHit } as CSSProperties}>
      {levels.map(level => <option key={level} value={level}>{t(`pivot.${level}`)}</option>)}
    </select>
    </>}
    {model.show?.selectionLabel !== false && clearBox && <button ref={clearButton} type="button" className={focusRing} data-ov-paper-hit="" tabIndex={-1} aria-label={t('pivot.clearTimeline')} disabled={!model.selection} onClick={() => void controller.clearTimeline(model.name, new AbortController().signal)}
      onKeyDown={event => {
        if (event.key === 'Tab') { event.preventDefault(); if (event.shiftKey) { if (levelPicker.current) levelPicker.current.focus(); else lastPeriod() } else focusGrid() }
        else if (event.key === 'Escape') { event.preventDefault(); focusGrid() }
      }}
      style={{ position: 'absolute', left: clearBox.x, top: clearBox.y, width: clearBox.width, height: clearBox.height, boxSizing: 'border-box', border: '1px solid #888', borderRadius: 'var(--ov-radius-item)', background: '#fff', color: '#242424', font: 'inherit', cursor: 'pointer', pointerEvents: 'auto', ...clearHit }}>{t('pivot.clear')}</button>}
    {trackBox && <button type="button" disabled tabIndex={-1} aria-label={t('pivot.noScroll')} title={t('pivot.noScrollHint')}
      style={styleAt(trackBox)} />}
    {draftLabel && <span role="status" style={{ position: 'absolute', left: 1, top: 1, width: 1, height: 1, overflow: 'hidden', clipPath: 'inset(50%)' }}>{draftLabel}</span>}
  </div>
}
