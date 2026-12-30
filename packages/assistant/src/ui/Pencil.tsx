import { useRef } from 'react'
import { english } from './i18n/english'
import type { PencilState } from './pencilState'
import { useAssistantStyles } from './styles'

/** Where the graphite point aims while the pencil is pointing. */
export type PencilPoint = 'left' | 'up' | 'down'

export interface PencilProps {
  state: PencilState
  /** Width and height in CSS pixels. Default 56. */
  size?: number
  /** The direction the point aims in the `pointing` state. Default `down`. */
  point?: PencilPoint
  /** The accessible name. Default: the English one of the state, from PENCIL_NAMES. */
  label?: string
}

/** The accessible name of the pencil in each state, in English. */
export const PENCIL_NAMES: Readonly<Record<PencilState, string>> = {
  idle: english['pencil.idle'],
  listening: english['pencil.listening'],
  thinking: english['pencil.thinking'],
  working: english['pencil.working'],
  pointing: english['pencil.pointing'],
  done: english['pencil.done'],
  unsure: english['pencil.unsure'],
}

/**
 * How the rays around the point turn to the side being pointed at. They turn about a spot on the barrel's axis chosen so
 * they land beside the body, clear of the arms and the eraser; the face never turns.
 */
const POINT_TURN: Readonly<Record<PencilPoint, { angle: number; origin: string } | null>> = {
  down: null,
  left: { angle: 90, origin: '48px 56px' },
  up: { angle: 180, origin: '48px 46px' },
}

/** The drawn pencil: a face on the barrel, with one extra drawn cue per state. Colours come from `--ov-assistant-*` tokens. */
export function Pencil({ state, size = 56, point = 'down', label = PENCIL_NAMES[state] }: PencilProps) {
  const frame = useRef<HTMLSpanElement>(null)
  useAssistantStyles(frame)
  const turn = POINT_TURN[point]
  return (
    <span ref={frame} className="ov-assistant ov-assistant-pencil" data-state={state}>
      <svg
        className="ov-pencil"
        role="img"
        aria-label={label}
        width={size}
        height={size}
        viewBox="0 0 96 96"
        focusable="false"
        data-state={state}
        data-point={point}
      >
        <g className="pencil-core">
          <path className="shaft" d="M31 19q0-5 5-5h24q5 0 5 5l-5 56-12 16-12-16z" />
          <path className="wood" d="m36 72 12 19 12-19-2 4-10 7-10-7z" />
          <path className="graphite" d="m44 84 4 7 4-7-4 2z" />
          {state === 'pointing' ? (
            <g className="pencil-point" style={turn ? { transform: `rotate(${turn.angle}deg)`, transformOrigin: turn.origin } : undefined}>
              <path className="rays" d="m38 88-4 2m14 1v3m14-6 4 2" />
            </g>
          ) : null}
          <path className="ferrule" d="M31 19q0-5 5-5h24q5 0 5 5l-.8 9H31.8z" />
          <path className="eraser" d="M36 14V9q0-4 4-4h16q4 0 4 4v5z" />
          <g className="arms">
            <path d="m33 49-7 4-2 7m39-11 7-5 1-7" />
            <circle cx="24" cy="61" r="2.6" />
            <circle cx="71" cy="36" r="2.6" />
          </g>
          <g className="face">
            <g className="eyes">
              <ellipse className="eye" cx="43" cy="43" rx="2.5" ry="3.3" />
              <ellipse className="eye" cx="53" cy="43" rx="2.5" ry="3.3" />
              <circle className="pupil" cx="43.7" cy="44" r="1.05" />
              <circle className="pupil" cx="53.7" cy="44" r="1.05" />
              <path className="brow" d="m40 38 5-1m5 0 5 1" />
            </g>
            {state === 'done' ? (
              <path className="done-mouth" d="m44 53 3 3 6-7" />
            ) : state === 'unsure' ? (
              <path className="unsure-mouth" d="m44 56 3-2 3 2 3-2" />
            ) : (
              <path className="mouth" d="M45 54q3 3 6 0" />
            )}
          </g>
          {state === 'working' ? (
            <g className="scribble">
              <path d="M33 87q-4-5-8 0t-8 0-5-2M22 92h11" />
            </g>
          ) : null}
          {state === 'listening' ? (
            <g className="listen">
              <path d="M29 15q-3-3 0-6m-4 7q-4-4 0-9" />
            </g>
          ) : null}
          {state === 'thinking' ? (
            <g className="thought">
              <circle cx="70" cy="13" r="2.2" />
              <circle cx="77" cy="8" r="3.1" />
              <circle cx="84" cy="5" r="1.8" />
            </g>
          ) : null}
          {state === 'done' ? <path className="star" d="m72 14 2.4 4.8 5.3.8-3.8 3.7.9 5.2-4.8-2.5-4.7 2.5.9-5.2-3.8-3.7 5.3-.8z" /> : null}
          {state === 'unsure' ? (
            <g className="unsure">
              <path className="bubble" d="M70 7h15a4 4 0 0 1 4 4v7a4 4 0 0 1-4 4h-6l-4 4v-4h-5a4 4 0 0 1-4-4v-7a4 4 0 0 1 4-4z" />
              <path className="question" d="M75 12q.4-2 2.5-2 2.7 0 2.7 2.3 0 1.7-2.2 2.8-.9.5-.9 1.8m0 2.1v.1" />
            </g>
          ) : null}
        </g>
      </svg>
    </span>
  )
}
