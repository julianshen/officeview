import { useContext, useEffect, useId, useRef, useState, type CSSProperties, type MouseEvent, type ReactElement } from 'react'
import type { GridSelection, ScrollWindow, SortSpec, FilterSpec, ColumnRule, TypedCondition } from '../../xlsx/view/contracts'
import type { ProjectedSheetMetrics } from '../../xlsx/view/projection'
import { columnToLetters } from '../../xlsx/view/coordinates'
import { logicalToViewport, type ViewportSize } from '../../xlsx/view/scrollWindow'
import { frozenViewportSize } from '../../xlsx/view/frozenPanes'
import { rowContains, boundedSelectionText } from '../../xlsx/view/selection'
import { sheet } from '../../i18n/en/sheet'
import { TextContext, useText } from '../../i18n/react'
import type { T } from '../../i18n/types'
import { useControlMedia } from './controlMedia'
import type { Announce, SheetLine, SheetNotice } from './sheetWords'

import { ArrowUpDown, ArrowUp, ArrowDown, Loader2, Filter, Ellipsis, ArrowUpLeft } from 'lucide-react'
import { Icon } from '../Icon'
import { m } from 'motion/react'
import { popover, useMotionProps } from '../motion/presets'
import { buttonCls, focusRing, insetFocusRing, menuItemCls, panelCls } from '../ui/kit'

export const GRID_HEADER_SIZE = 44
/** Header strip token names (WCAG AA on `header`: text/action/active >= 4.5:1). An applied sort or filter is
 * `active` text plus an accent dot: the neutral accent alone reads as plain text. */
export const HEADER_COLORS = Object.freeze({
  background: 'header',
  text: 'header-text',
  action: 'icon',
  active: 'text',
} as const)
/** Desktop header layout: label font, per-letter estimate and one action target's width (CSS px; its 14 px glyph is centred). */
const LABEL_FONT_PX = 12, LABEL_LETTER_PX = 7, LABEL_PAD_PX = 4, ACTION_PX = 16
/** Row-number label font and per-digit width (tabular figures). */
const ROW_FONT_PX = 12, ROW_DIGIT_PX = 7.2, ROW_PAD_PX = 10
/** Row-header gutter wide enough for the largest visible row number (seven digits at row 1048576). */
export function rowGutterWidth(lastLabel: number): number {
  return Math.max(GRID_HEADER_SIZE, Math.ceil(String(Math.max(1, Math.floor(lastLabel))).length * ROW_DIGIT_PX + ROW_PAD_PX))
}
/** Visually hidden yet focusable and named (a compact header's actions). */
const visuallyHidden: CSSProperties = { position: 'absolute', width: 1, height: 1, minWidth: 0, minHeight: 0, margin: -1, padding: 0, border: 0, overflow: 'hidden', clip: 'rect(0 0 0 0)', whiteSpace: 'nowrap' }
export interface HeaderSelectionOptions { toggle: boolean; extend: boolean }
export interface GridHeadersProps {
  projection: ProjectedSheetMetrics
  window: ScrollWindow
  viewport: ViewportSize
  coarse?: boolean
  columns: readonly number[]
  selection: GridSelection
  sort: SortSpec | null
  controlMode?: boolean
  touchControls?: boolean
  onSelect?: (kind: 'row' | 'column', index: number, options: HeaderSelectionOptions, event: MouseEvent<HTMLButtonElement>) => void
  onSelectAll?: () => void
  controlColumn?: number | null
  filter?: FilterSpec | null
  onSortCycle?: (col: number, shift: boolean, invoker: HTMLButtonElement) => void
  pendingSortColumn?: number | null
  onFilter?: (col: number, invoker: HTMLButtonElement) => void
  onSortDialog?: (col: number, invoker: HTMLButtonElement) => void
  onNotice?: Announce
  /** Row-header gutter width (CSS px); default GRID_HEADER_SIZE. */
  gutter?: number
}
/** Viewport CSS geometry, shared by both strips; DPR is applied by the painter,
 * not again to DOM CSS coordinates. ScrollWindow already includes recentering. */
export function gridHeaderBox(projection: ProjectedSheetMetrics, window: ScrollWindow, kind: 'row' | 'column', index: number) {
  const axis = kind === 'row' ? projection.rows : projection.cols
  const point = logicalToViewport(window, kind === 'row' ? { x: 0, y: axis.start(index) } : { x: axis.start(index), y: 0 })
  return kind === 'row' ? { x: 0, y: point.y, width: GRID_HEADER_SIZE, height: axis.size(index) * window.zoom }
    : { x: point.x, y: 0, width: axis.size(index) * window.zoom, height: GRID_HEADER_SIZE }
}
/** DOM geometry stays in the bounded pane even for a giant authored cell. */
export function viewportHeaderBox(projection: ProjectedSheetMetrics, window: ScrollWindow, viewport: ViewportSize, kind: 'row' | 'column', index: number) {
  const full = gridHeaderBox(projection, window, kind, index), length = kind === 'row' ? viewport.height : viewport.width
  const near = kind === 'row' ? full.y : full.x, size = kind === 'row' ? full.height : full.width
  // A scrolling row/column never shows through a pinned frozen strip.
  const frozen = window.frozen, pinned = frozenViewportSize(frozen, window.zoom)
  const isPinned = kind === 'row' ? Boolean(frozen?.top) && index < frozen!.rows : Boolean(frozen?.left) && index < frozen!.cols
  const floor = isPinned ? 0 : kind === 'row' ? pinned.y : pinned.x
  const start = Math.min(length, Math.max(floor, near)), end = Math.min(length, Math.max(start, near + size))
  return kind === 'row' ? { ...full, y: start, height: end - start } : { ...full, x: start, width: end - start }
}
type SelectionPart = GridSelection['ranges'][number]
/** Sorted, merged copy; S6.1 parts may overlap (a Shift extension keeps its
 * Ctrl prefix), so header fullness is a union, never a sum. */
function mergeIntervals(intervals: readonly { lo: number; hi: number }[]): { lo: number; hi: number }[] {
  const out: { lo: number; hi: number }[] = []
  for (const next of [...intervals].sort((a, b) => a.lo - b.lo)) {
    const previous = out[out.length - 1]
    if (previous && next.lo <= previous.hi + 1) previous.hi = Math.max(previous.hi, next.hi)
    else out.push({ ...next })
  }
  return out
}
/** Worker `ref` row sets need a resolver this shell does not have, so their
 * membership is unknown (undefined: aria-selected is omitted, not false). */
export function cellSelected(ranges: readonly SelectionPart[], at: { row: number; col: number }): boolean | undefined {
  let unknown = false
  for (const part of ranges) {
    if (!part.cols.some(c => at.col >= c.c0 && at.col <= c.c1)) continue
    if (part.rows.kind === 'ref') unknown = true
    else if (rowContains(part.rows, at.row)) return true
  }
  return unknown ? undefined : false
}
const OPERATORS: Record<Exclude<Extract<TypedCondition, { op: string }>['op'], 'between'>, `sheet.op${string}` & keyof typeof sheet> = {
  gt: 'sheet.opGt', gte: 'sheet.opGte', lt: 'sheet.opLt', lte: 'sheet.opLte', eq: 'sheet.opEq', neq: 'sheet.opNeq', contains: 'sheet.opContains',
  'not-contains': 'sheet.opNotContains', begins: 'sheet.opBegins', ends: 'sheet.opEnds', before: 'sheet.opBefore', after: 'sheet.opAfter',
}
const PRESETS = {
  today: 'sheet.presetToday', yesterday: 'sheet.presetYesterday', tomorrow: 'sheet.presetTomorrow',
  thisWeek: 'sheet.presetThisWeek', thisMonth: 'sheet.presetThisMonth', thisYear: 'sheet.presetThisYear',
} as const
export function columnRuleDescription(rule: ColumnRule, t: T<typeof sheet>): string {
  if (rule.kind === 'compound') return boundedSelectionText(t(rule.connective === 'and' ? 'sheet.ruleBoth' : 'sheet.ruleEither', { first: columnRuleDescription(rule.first, t), second: columnRuleDescription(rule.second, t) }))
  if (rule.kind === 'values') return rule.selection.mode === 'allExcept' ? t('sheet.ruleExcept', { n: rule.selection.excluded.count }) : rule.selection.mode === 'include' ? t('sheet.ruleIncluded', { n: rule.selection.keys.count }) : t('sheet.ruleAll')
  if (rule.kind === 'datePreset') return t('sheet.rulePeriod', { period: t(PRESETS[rule.preset]) })
  const text = (input: typeof rule.first) => typeof input === 'object'
    ? `${String(input.year).padStart(4, '0')}-${String(input.month).padStart(2, '0')}-${String(input.day).padStart(2, '0')}` : String(input)
  const value = text(rule.first)
  return boundedSelectionText(rule.op === 'between' ? t('sheet.ruleRange', { value, through: text(rule.second!) }) : t('sheet.ruleOne', { op: t(OPERATORS[rule.op]), value }))
}
const SORTED = { ascending: 'sheet.sortedAsc', descending: 'sheet.sortedDesc' } as const
const COLUMN = { none: 'sheet.column', ascending: 'sheet.columnAsc', descending: 'sheet.columnDesc' } as const
const SELECT_COLUMN = { none: 'sheet.selectColumn', ascending: 'sheet.selectColumnAsc', descending: 'sheet.selectColumnDesc' } as const
function columnName(t: T<typeof sheet>, keys: typeof COLUMN | typeof SELECT_COLUMN, name: string, priority: number, direction: 'ascending' | 'descending' | undefined): string {
  return direction ? t(keys[direction], { name, n: priority + 1 }) : t(keys.none, { name })
}
/** How one column is sorted and filtered, and the lines that say so. */
function columnLines(props: GridHeadersProps, col: number) {
  const priority = props.sort?.keys.findIndex(key => key.col === col) ?? -1
  const direction = priority < 0 ? undefined : props.sort!.keys[priority].order === 'asc' ? 'ascending' as const : 'descending' as const
  const rule = props.filter?.columns.get(col)
  const label: SheetLine = t => columnName(t, COLUMN, columnToLetters(col), priority, direction)
  const description: SheetLine = t => rule ? columnRuleDescription(rule, t) : t('sheet.noFilter')
  return { priority, direction, rule, label, description }
}
function columnNotice(props: GridHeadersProps, col: number): SheetNotice {
  const { label, description } = columnLines(props, col)
  return { id: `sheet.column:${col}`, line: t => `${label(t)}; ${description(t)}` }
}
function selectedColumn(props: GridHeadersProps, col: number): boolean | undefined {
  const parts = props.selection.ranges.filter(part => part.cols.some(c => col >= c.c0 && col <= c.c1))
  const last = props.projection.rows.logicalCount - 1, intervals: { lo: number; hi: number }[] = []
  let unknown = false
  for (const part of parts) {
    if (part.rows.kind === 'intervals') for (const r of part.rows.intervals) intervals.push({ lo: r.r0, hi: r.r1 })
    else if (part.rows.kind === 'ref') unknown = true
  }
  const merged = mergeIntervals(intervals)
  if (merged.length === 1 && merged[0].lo <= 0 && merged[0].hi >= last) return true
  const sparse = parts.filter(part => part.rows.kind === 'list' || part.rows.kind === 'bitset')
  if (sparse.length) {
    // Fill only the gaps the intervals leave; bounded sets cannot cover more
    // rows than they hold, so a larger gap is decided without scanning it.
    const capacity = sparse.reduce((n, part) => n + (part.rows.kind === 'list' ? part.rows.rows.length : part.rows.kind === 'bitset' ? part.rows.count : 0), 0)
    let next = 0, gap = 0
    const gaps: { lo: number; hi: number }[] = []
    for (const r of merged) { if (r.lo > next) gaps.push({ lo: next, hi: Math.min(last, r.lo - 1) }); next = Math.max(next, r.hi + 1) }
    if (next <= last) gaps.push({ lo: next, hi: last })
    for (const g of gaps) gap += g.hi - g.lo + 1
    if (gap <= capacity && gaps.every(g => { for (let row = g.lo; row <= g.hi; row++) if (!sparse.some(part => rowContains(part.rows, row))) return false; return true })) return true
  }
  return unknown ? undefined : false
}
function selectedRow(props: GridHeadersProps, row: number): boolean | undefined {
  const cols: { lo: number; hi: number }[] = []
  let unknown = false
  for (const part of props.selection.ranges) {
    if (part.rows.kind === 'ref') unknown = true
    else if (rowContains(part.rows, row)) for (const c of part.cols) cols.push({ lo: c.c0, hi: c.c1 })
  }
  const merged = mergeIntervals(cols)
  if (merged.length === 1 && merged[0].lo <= 0 && merged[0].hi >= props.projection.cols.logicalCount - 1) return true
  return unknown ? undefined : false
}
// A mouse press must not move focus onto a header control outside control mode.
const keepGridFocus = (event: MouseEvent<HTMLButtonElement>) => { if (event.currentTarget.tabIndex < 0) event.preventDefault() }
export function GridHeaders(props: GridHeadersProps): ReactElement {
  const t = useText(sheet), tag = useContext(TextContext)?.tag
  const coarsePointer = useControlMedia('(pointer: coarse)'), touch = props.touchControls ?? coarsePointer
  const actions = Boolean(props.onSortCycle || props.onFilter || props.onSortDialog)
  const height = columnHeaderHeight(touch, actions, Boolean(props.onSortDialog))
  const gutter = props.gutter ?? GRID_HEADER_SIZE
  const target = { minHeight: GRID_HEADER_SIZE, minWidth: touch ? GRID_HEADER_SIZE : 0, overflow: 'hidden' }
  // Desktop: a column too narrow for its label plus the action glyphs (or any
  // column at <= 50% zoom) shows its label only; its actions stay named and
  // focusable (control mode), and focus reveals them over the neighbours.
  const [focusCol, setFocusCol] = useState<number | null>(null)
  // Spec §9.3: 44px minimum control targets on mobile, with deterministic
  // ownership. A column narrower than 44px cannot hold 44px targets without
  // overlapping a neighbour's, so on a coarse pointer the active cell's narrow
  // column gets a corner-lane disclosure ("Actions for column B", under
  // "Select worksheet", in a lane no column owns) that opens its select, sort,
  // filter and more-sort buttons as native ≥44x44 targets. The disclosure is
  // a semantic button (aria-expanded/controls); Escape, an action or a tap
  // outside closes it, and focus returns to it in control mode.
  const narrowTouch = (col: number) => touch && viewportHeaderBox(props.projection, props.window, props.viewport, 'column', col).width < GRID_HEADER_SIZE
  const activeCol = props.selection.active?.col
  const laneCol = touch && (actions || props.onSelect) && activeCol !== undefined && props.columns.includes(activeCol) && narrowTouch(activeCol) ? activeCol : undefined
  const [openLane, setOpenLane] = useState<number | null>(null)
  // The group belongs to one lane column: another active column closes it, and
  // returning to the first one does not reopen it (state adjusted during render).
  const [laneFor, setLaneFor] = useState(laneCol)
  if (laneFor !== laneCol) { setLaneFor(laneCol); setOpenLane(null) }
  const laneOpen = laneCol !== undefined && laneFor === laneCol && openLane === laneCol
  const laneButton = useRef<HTMLButtonElement | null>(null), laneGroup = useRef<HTMLDivElement | null>(null)
  const laneId = `${useId()}-lane`
  const closeLane = (refocus: boolean) => {
    setOpenLane(null)
    if (refocus && props.controlMode) laneButton.current?.focus()
  }
  useEffect(() => {
    if (!laneOpen) return
    // Control mode moves focus into the opened group; pointer use leaves it on the grid.
    if (props.controlMode) laneGroup.current?.querySelector('button')?.focus()
    const outside = (event: Event) => {
      const target = event.target as Node | null
      if (target && !laneGroup.current?.contains(target) && !laneButton.current?.contains(target)) setOpenLane(null)
    }
    // The owner document: a viewer rendered into a popup window listens there.
    const doc = laneButton.current?.ownerDocument ?? document
    doc.addEventListener('pointerdown', outside, true)
    return () => doc.removeEventListener('pointerdown', outside, true)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [laneOpen])
  // Touch: a column at least 44px wide but too narrow for its actions side by
  // side shows a disclosure in its actions row; the open column's group sits
  // under its header, with the lane's close rules (Escape, an action, a tap outside).
  const [openCol, setOpenCol] = useState<number | null>(null)
  if (openCol !== null && (!touch || !props.columns.includes(openCol))) setOpenCol(null)
  const colButton = useRef<HTMLButtonElement | null>(null), colGroup = useRef<HTMLDivElement | null>(null)
  const colGroupId = `${laneId}-col`
  const closeCol = (refocus: boolean) => {
    setOpenCol(null)
    if (refocus && props.controlMode) colButton.current?.focus()
  }
  useEffect(() => {
    if (openCol === null) return
    if (props.controlMode) colGroup.current?.querySelector('button')?.focus()
    const outside = (event: Event) => {
      const target = event.target as Node | null
      if (target && !colGroup.current?.contains(target) && !colButton.current?.contains(target)) setOpenCol(null)
    }
    // The owner document: a viewer rendered into a popup window listens there.
    const doc = colButton.current?.ownerDocument ?? document
    doc.addEventListener('pointerdown', outside, true)
    return () => doc.removeEventListener('pointerdown', outside, true)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openCol])
  // Enter only: the header's overflow clips the group the moment it closes.
  const laneMotion = useMotionProps(popover, true, laneGroup), colMotion = useMotionProps(popover, true, colGroup)
  const laneTarget = (index: number): CSSProperties => ({ ...target, position: 'absolute', left: 0, top: GRID_HEADER_SIZE * index, width: GRID_HEADER_SIZE, height: GRID_HEADER_SIZE })
  return <div role="row" aria-rowindex={1} data-officeview-ui="grid-headers" lang={tag} onPointerDown={event => event.stopPropagation()} onDoubleClick={event => event.stopPropagation()} style={{ position: 'absolute', top: 0, left: 0, height, width: '100%', zIndex: 2, background: 'var(--ov-color-header)', boxShadow: 'inset 0 -1px var(--ov-color-gridline)' }}>
    <div role="columnheader" aria-colindex={1} aria-label={t('sheet.corner')} style={{ position: 'absolute', left: 0, width: gutter, height: laneCol === undefined ? GRID_HEADER_SIZE : height, zIndex: 1 }}>
      <button type="button" aria-label={t('sheet.selectAll')} className="ov:bg-header ov:text-header-text ov:border-0 ov:px-1 ov:py-1 ov:flex ov:items-center ov:justify-center ov:hover:bg-hover" tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus} onClick={props.onSelectAll} style={{ width: gutter, height: GRID_HEADER_SIZE }}><Icon icon={ArrowUpLeft} name="corner" size={14} /></button>
      {laneCol !== undefined && <>
        <button ref={laneButton} type="button" data-header-lane={laneCol} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
          aria-label={t('sheet.actionsFor', { name: columnToLetters(laneCol) })} aria-expanded={laneOpen} aria-controls={laneId}
          onClick={() => setOpenLane(laneOpen ? null : laneCol)} onKeyDown={event => { if (event.key === 'Escape' && laneOpen) { event.preventDefault(); event.stopPropagation(); closeLane(true) } }}
          className="ov:bg-header ov:text-header-text ov:border-0 ov:px-1 ov:py-1 ov:flex ov:items-center ov:justify-center ov:hover:bg-hover"
          style={{ ...target, position: 'absolute', left: 0, top: GRID_HEADER_SIZE, width: GRID_HEADER_SIZE, height: GRID_HEADER_SIZE }}>
          <span className="ov:mr-0.5">{columnToLetters(laneCol)}</span><Icon icon={Ellipsis} name="ellipsis" size={14} />
        </button>
        {laneOpen && <m.div {...laneMotion} id={laneId} role="group" aria-label={t('sheet.columnActions', { name: columnToLetters(laneCol) })} data-officeview-ui="header-lane"
          className={panelCls('popover')}
          onKeyDown={event => { if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); closeLane(true) } }}
          onClick={() => { setOpenLane(null) }}
          style={{ ...PANEL_LANE, top: GRID_HEADER_SIZE * 2, width: GRID_HEADER_SIZE }}>
          {props.onSelect && <button type="button" data-header-column={laneCol} data-header-lane={laneCol} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
            aria-label={t('sheet.selectWhole', { name: columnToLetters(laneCol) })} style={laneTarget(0)}
            className={PANEL_ITEM}
            onClick={event => props.onSelect?.('column', laneCol, { toggle: event.ctrlKey || event.metaKey, extend: event.shiftKey }, event)}>{columnToLetters(laneCol)}</button>}
          {actions && columnActions(props, t, laneCol, index => laneTarget(index + (props.onSelect ? 1 : 0)), undefined, false, true)}
        </m.div>}
      </>}
    </div>
    {props.columns.map(col => {
      const box = viewportHeaderBox(props.projection, props.window, props.viewport, 'column', col), { priority, direction, label: labelLine, description: ruleLine } = columnLines(props, col)
      if (props.coarse) box.width = Math.min(GRID_HEADER_SIZE, props.viewport.width - box.x)
      const selected = selectedColumn(props, col), label = labelLine(t), description = ruleLine(t)
      const actions = Boolean(props.onSortCycle || props.onFilter || props.onSortDialog)
      // A touch target keeps its 44px floor only while the column is that wide;
      // narrower, it is clamped (and the header clips) so a neighbour's control
      // never overlaps and steals the hit (spec §9.3 deterministic ownership).
      const letters = columnToLetters(col), labelPx = letters.length * LABEL_LETTER_PX + LABEL_PAD_PX
      const actionsPx = (props.onSortDialog ? 3 : 2) * ACTION_PX
      const compact = !touch && actions && (props.window.zoom <= 0.5 || box.width < labelPx + actionsPx)
      const revealed = compact && focusCol === col
      const width = revealed ? Math.max(box.width, labelPx + actionsPx) : box.width
      // A label wider than its column shrinks instead of truncating ("XFD", not "X..").
      const labelFont = touch || box.width >= labelPx ? LABEL_FONT_PX : Math.max(6, (box.width - 2) / (letters.length * LABEL_LETTER_PX / LABEL_FONT_PX))
      const cellTarget = touch ? { ...target, minWidth: Math.min(GRID_HEADER_SIZE, box.width), width: box.width, flex: 'none' } : { ...target, flex: '1 1 auto', minWidth: 0 }
      const actionTarget: CSSProperties = touch ? cellTarget : compact && !revealed ? { ...target, ...visuallyHidden } : { ...target, flex: 'none', width: ACTION_PX }
      const iconClip = { display: 'block', width: touch ? box.width : undefined, overflow: 'hidden', textAlign: 'center' as const }
      const count = props.onSortDialog ? 3 : 2, inline = box.width >= count * GRID_HEADER_SIZE, open = openCol === col
      // Desktop: idle action icons stay quiet until the header is hovered or holds
      // focus, so the letter reads first; an applied sort or filter, a pending
      // sort and the selected column always show theirs (Task 8 visual review).
      const quiet = !touch && !compact && !selected
      return <div key={col} role="columnheader" className={quiet ? 'ov:group' : undefined} aria-colindex={col + 2} aria-label={label} aria-selected={selected} aria-sort={priority === 0 ? direction : undefined}
        onFocus={() => setFocusCol(col)} onBlur={event => { if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setFocusCol(current => current === col ? null : current) }}
        style={{ position: 'absolute', left: 0, transform: `translateX(${gutter + box.x}px)`, width, height, overflow: open ? 'visible' : 'hidden', display: 'flex', flexDirection: touch ? 'column' : 'row', alignItems: 'stretch', boxSizing: 'border-box', boxShadow: 'inset -1px 0 var(--ov-color-gridline)', ...(revealed || open ? { zIndex: 3, background: 'var(--ov-color-header)' } : {}) }}>
        <button type="button" aria-label={columnName(t, SELECT_COLUMN, letters, priority, direction)} data-header-column={col} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
          aria-description={actions ? description : undefined} title={`${label}; ${description}`}
          onClick={event => { props.onNotice?.(columnNotice(props, col)); props.onSelect?.('column', col, { toggle: event.ctrlKey || event.metaKey, extend: event.shiftKey }, event) }}
          className={HEADER_LABEL}
          style={cellTarget}><span style={{ ...iconClip, whiteSpace: 'nowrap', fontSize: labelFont }}>{letters}</span></button>
        {actions && !narrowTouch(col) && (!touch ? columnActions(props, t, col, () => actionTarget, iconClip, quiet)
          : <div style={{ display: 'flex', width: box.width, height: GRID_HEADER_SIZE, flex: 'none' }}>{inline
            ? columnActions(props, t, col, () => ({ ...target, flex: 'none', width: box.width / count, minWidth: GRID_HEADER_SIZE }))
            : <>
              <button ref={open ? colButton : undefined} type="button" data-header-disclosure={col} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
                aria-label={t('sheet.actionsFor', { name: letters })} aria-expanded={open} aria-controls={open ? colGroupId : undefined}
                onClick={() => setOpenCol(open ? null : col)} onKeyDown={event => { if (event.key === 'Escape' && open) { event.preventDefault(); event.stopPropagation(); closeCol(true) } }}
                className="ov:bg-transparent ov:text-icon ov:border-0 ov:px-1 ov:py-0 ov:flex ov:items-center ov:justify-center ov:hover:bg-hover"
                style={cellTarget}><span style={iconClip}><Icon icon={Ellipsis} name="ellipsis" size={14} /></span></button>
              {open && <m.div {...colMotion} id={colGroupId} role="group" aria-label={t('sheet.columnActions', { name: letters })} data-officeview-ui="header-actions"
                className={panelCls('popover')}
                onKeyDown={event => { if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); closeCol(true) } }}
                onClick={() => { setOpenCol(null) }}
                style={{ ...PANEL_LANE, top: height, width: GRID_HEADER_SIZE, height: count * GRID_HEADER_SIZE }}>
                {columnActions(props, t, col, index => laneTarget(index), undefined, false, true)}
              </m.div>}
            </>}</div>)}
      </div>
    })}
  </div>
}
/** Header buttons: the ghost icon button with the ring drawn inside, since the header cell clips its overflow. */
const HEADER_BUTTON = buttonCls('ghost', 'icon').replace(focusRing, insetFocusRing)
/** The kit button's colour transition. */
const COLOUR_TRANSITION = ' ov:transition-colors ov:duration-150 ov:ease-out ov:motion-reduce:transition-none'
/**
 * The column label button: the header button in the header text colour, with no colour transition. The strip behind
 * it changes colour at once on a theme change; a fading label would show the old theme's text on the new strip.
 */
const HEADER_LABEL = HEADER_BUTTON.replace('ov:text-text', 'ov:text-header-text').replace(COLOUR_TRANSITION, '')
/** Hidden until the header is hovered or focused (or the button itself has keyboard focus). */
const QUIET = 'ov:opacity-0 ov:group-hover:opacity-100 ov:group-focus-within:opacity-100 ov:focus-visible:opacity-100 ov:transition-opacity ov:motion-reduce:transition-none'
/** The disclosure panels are exactly the 44 px lane their targets fill (§9.3 ownership), so the kit popover's
 * padding is dropped and its buttons are placed by `style(i)`. */
const PANEL_LANE: CSSProperties = { position: 'absolute', left: 0, zIndex: 3, padding: 0 }
const PANEL_ITEM = `${menuItemCls} ov:justify-center`
/** Idle action glyphs take the icon colour; an applied one keeps the kit's text colour and gains the accent dot. */
const IDLE = 'ov:enabled:text-icon'
const AppliedMark = () => <span data-applied-mark="" aria-hidden="true" className="ov:absolute ov:left-1/2 ov:top-[calc(50%+9px)] ov:size-0.5 ov:-translate-x-1/2 ov:rounded-full ov:bg-accent ov:pointer-events-none" />
/**
 * The control a popup returns focus to: the pressed button, or, for a button inside a disclosure panel (which closes
 * as the popup opens, unmounting the button), the column's disclosure button.
 */
const popupInvoker = (button: HTMLButtonElement, menu: boolean): HTMLButtonElement =>
  menu ? button.closest('[role=columnheader]')?.querySelector<HTMLButtonElement>('button[data-header-disclosure]') ?? button : button
/** Sort / filter / more-sort buttons of one column; `style(i)` places the i-th. `menu`: inside a disclosure panel. */
function columnActions(props: GridHeadersProps, t: T<typeof sheet>, col: number, style: (index: number) => CSSProperties, iconClip: CSSProperties = { display: 'block', overflow: 'hidden', textAlign: 'center' }, quiet = false, menu = false): ReactElement {
  const { rule, direction, label, description: ruleLine } = columnLines(props, col), description = ruleLine(t), name = columnToLetters(col)
  const sorted = t(props.pendingSortColumn === col ? 'sheet.isSorting' : direction ? SORTED[direction] : 'sheet.unsorted')
  const base = menu ? PANEL_ITEM : `${HEADER_BUTTON} ov:relative`
  return <>
    <button type="button" data-action-column={col} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
      style={style(0)} disabled={!props.onSortCycle} aria-label={t('sheet.cycleSort', { name })}
      aria-busy={props.pendingSortColumn === col ? true : undefined}
      aria-description={sorted}
      aria-pressed={Boolean(direction)} title={`${label(t)}; ${sorted}`}
      className={`${base} ${direction ? '' : IDLE} ${quiet && !direction && props.pendingSortColumn !== col ? QUIET : ''}`}
      onClick={event => props.onSortCycle?.(col, event.shiftKey, event.currentTarget)}>
      <span style={iconClip}>
        {props.pendingSortColumn === col ? <Icon icon={Loader2} name="loader" size={14} className="ov:motion-safe:animate-spin" />
          : direction === 'ascending' ? <Icon icon={ArrowUp} name="arrow-up" size={14} />
          : direction === 'descending' ? <Icon icon={ArrowDown} name="arrow-down" size={14} />
          : <Icon icon={ArrowUpDown} name="arrow-up-down" size={14} />}
      </span>
      {direction && <AppliedMark />}
    </button>
    <button type="button" data-action-column={col} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
      style={style(1)} disabled={!props.onFilter} aria-label={t('sheet.filterColumn', { name, rule: description })}
      aria-pressed={Boolean(rule)} title={description}
      className={`${base} ${rule ? '' : IDLE} ${quiet && !rule ? QUIET : ''}`}
      onClick={event => { props.onNotice?.(columnNotice(props, col)); props.onFilter?.(col, popupInvoker(event.currentTarget, menu)) }}>
      <span style={iconClip}>
        <Icon icon={Filter} name="filter" size={14} fill={rule ? 'currentColor' : 'none'} />
      </span>
      {rule && <AppliedMark />}
    </button>
    {props.onSortDialog && <button type="button" data-action-column={col} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
      style={style(2)} aria-label={t('sheet.moreSort', { name })}
      className={`${base} ${IDLE} ${quiet ? QUIET : ''}`}
      onClick={event => props.onSortDialog?.(col, popupInvoker(event.currentTarget, menu))}>
      <span style={iconClip}><Icon icon={Ellipsis} name="ellipsis" size={14} /></span>
    </button>}
  </>
}
/** Touch: a label row plus one actions row (spec §9.3 44px targets); else one row. */
export function columnHeaderHeight(touch: boolean, actions: boolean, more: boolean): number {
  void more
  return GRID_HEADER_SIZE * (touch && actions ? 2 : 1)
}
/** `cancelX`: the row's horizontal transform, undone so the header stays in the gutter. */
export function GridRowHeader({ props, slot, cancelX = 0 }: { props: GridHeadersProps; slot: number; cancelX?: number }): ReactElement {
  const t = useText(sheet), tag = useContext(TextContext)?.tag
  const row = props.projection.order.displayToSource(slot), box = viewportHeaderBox(props.projection, props.window, props.viewport, 'row', slot)
  const gutter = props.gutter ?? GRID_HEADER_SIZE
  // A row cut by the pane edge keeps its label where the whole row would put it
  // (no re-centring as it scrolls in: that would be a layout shift); a row taller
  // than the pane centres in its visible part.
  const full = gridHeaderBox(props.projection, props.window, 'row', slot)
  const label = full.height <= props.viewport.height ? { top: full.y - box.y, height: full.height } : { top: 0, height: box.height }
  return <div role="rowheader" aria-colindex={1} lang={tag} aria-label={t('sheet.row', { name: String(slot + 1) })} aria-selected={selectedRow(props, row)}
    data-officeview-ui="row-header" onPointerDown={event => event.stopPropagation()} onDoubleClick={event => event.stopPropagation()}
    style={{ position: 'absolute', width: gutter, height: '100%', pointerEvents: 'auto', background: 'var(--ov-color-header)', boxShadow: 'inset -1px 0 var(--ov-color-gridline)', ...(cancelX ? { transform: `translateX(${-cancelX}px)` } : {}) }}>
    <button type="button" aria-label={t('sheet.selectRow', { name: String(slot + 1) })} data-header-row={slot} tabIndex={props.controlMode ? 0 : -1} onMouseDown={keepGridFocus}
      onClick={event => props.onSelect?.('row', row, { toggle: event.ctrlKey || event.metaKey, extend: event.shiftKey }, event)}
      className="ov:bg-transparent ov:text-header-text ov:border-0 ov:px-1 ov:py-0 ov:flex ov:items-center ov:justify-center ov:hover:bg-hover"
      style={{ position: 'absolute', top: label.top + label.height / 2, transform: 'translateY(-50%)', minWidth: GRID_HEADER_SIZE, minHeight: GRID_HEADER_SIZE, width: gutter }}><span style={{ display: 'block', height: label.height, overflow: 'hidden', whiteSpace: 'nowrap', fontVariantNumeric: 'tabular-nums', fontSize: Math.min(ROW_FONT_PX, label.height), lineHeight: `${label.height}px` }}>{slot + 1}</span></button>
  </div>
}
