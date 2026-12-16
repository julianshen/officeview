import { useRef } from 'react'
import type { PencilState } from './pencilState'
import { useAssistantStyles, useReducedMotion } from './styles'

export interface PencilProps {
  state: PencilState
  /** Width and height in CSS pixels. Default 56. */
  size?: number
}

/** The accessible name of the pencil in each state. */
export const PENCIL_NAMES: Readonly<Record<PencilState, string>> = {
  idle: 'Assistant',
  listening: 'Assistant is listening',
  thinking: 'Assistant is thinking',
  working: 'Assistant is working',
  pointing: 'Assistant is pointing at something',
  done: 'Assistant is done',
  unsure: 'Assistant is unsure',
}

const token = (name: string, fallback: string) => `var(--ov-color-${name}, ${fallback})`

/** Badge fill and glyph ink per state: token pairs designed to contrast in both themes. */
const BADGE: Readonly<Record<Exclude<PencilState, 'idle'>, { fill: string; ink: string }>> = {
  listening: { fill: token('hover', '#f4f4f5'), ink: token('text', '#09090b') },
  thinking: { fill: token('hover', '#f4f4f5'), ink: token('text', '#09090b') },
  working: { fill: token('accent', '#18181b'), ink: token('on-accent', '#fafafa') },
  pointing: { fill: token('accent', '#18181b'), ink: token('on-accent', '#fafafa') },
  done: { fill: token('accent', '#18181b'), ink: token('on-accent', '#fafafa') },
  unsure: { fill: token('destructive', '#dc2626'), ink: token('on-destructive', '#ffffff') },
}

const GLYPH: Readonly<Record<Exclude<PencilState, 'idle' | 'listening'>, string>> = {
  thinking: '…',
  working: '⚙',
  pointing: '➜',
  done: '✓',
  unsure: '?',
}

function Badge({ state, moving }: { state: Exclude<PencilState, 'idle'>; moving: boolean }) {
  const { fill, ink } = BADGE[state]
  return (
    <g className="ov-assistant-pencil-badge" data-state={state} {...(moving ? { 'data-ov-assistant-motion': '' } : {})}>
      <circle cx="49" cy="15" r="11" style={{ fill, stroke: token('border', '#e4e4e7') }} strokeWidth="2" />
      {state === 'listening' ? (
        <path d="M46 10 q4 5 0 10 M50 7 q6 8 0 16" fill="none" style={{ stroke: ink }} strokeWidth="2" strokeLinecap="round" />
      ) : (
        <text x="49" y="20" textAnchor="middle" fontSize="13" fontWeight="700" fontFamily="system-ui, sans-serif" style={{ fill: ink }}>
          {GLYPH[state]}
        </text>
      )}
    </g>
  )
}

/** The placeholder pencil: a still SVG built from theme tokens, with a small badge per state. */
export function Pencil({ state, size = 56 }: PencilProps) {
  const frame = useRef<HTMLSpanElement>(null)
  useAssistantStyles(frame)
  const reduced = useReducedMotion()
  const moving = !reduced && (state === 'thinking' || state === 'working')
  return (
    <span ref={frame} className="ov-assistant ov-assistant-pencil" data-state={state}>
      <svg role="img" aria-label={PENCIL_NAMES[state]} width={size} height={size} viewBox="0 0 64 64" focusable="false">
        <g transform="rotate(40 30 34)">
          <rect x="24" y="8" width="12" height="7" rx="2.5" style={{ fill: token('destructive', '#dc2626'), opacity: 0.55 }} />
          <rect x="24" y="14" width="12" height="4" style={{ fill: token('muted', '#6b6b74') }} />
          <rect x="24" y="18" width="12" height="28" style={{ fill: token('accent', '#18181b') }} />
          <path d="M24 46 L36 46 L30 58 Z" style={{ fill: token('hover', '#f4f4f5'), stroke: token('border', '#e4e4e7') }} strokeWidth="1" />
          <path d="M28 54 L32 54 L30 58 Z" style={{ fill: token('text', '#09090b') }} />
        </g>
        {state === 'idle' ? null : <Badge state={state} moving={moving} />}
      </svg>
    </span>
  )
}
