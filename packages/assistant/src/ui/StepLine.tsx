import { describeStep, errorCode, isDeclined } from './steps'
import type { AssistantPart } from './types'

export const DOCUMENT_CHANGED_TEXT = 'A different document is open now'
export const STOPPED_TEXT = 'Stopped.'

type StepPart = Extract<AssistantPart, { type: 'step' }>

const GLYPHS = { running: '○', done: '✓', error: '!' } as const

/** A step's outcome as the UI shows it: still running, done, or failed (a declined start is not a failure). */
export function stepOutcome(part: StepPart): keyof typeof GLYPHS {
  if (part.phase === 'running') return 'running'
  return errorCode(part.step.result) !== undefined && !isDeclined(part.step.result) ? 'error' : 'done'
}

/** One step line: its glyph and its description, in the chat log and in the in-show callout. */
export function StepLine({ part }: { part: StepPart }) {
  const outcome = stepOutcome(part)
  return (
    <p className="ov-assistant-step" data-outcome={outcome}>
      <span className="ov-assistant-glyph" aria-hidden="true">
        {GLYPHS[outcome]}
      </span>
      <span>{describeStep(part.step, part.phase)}</span>
    </p>
  )
}
