import { english } from './i18n/english'
import { useWords } from './i18n/react'
import type { T } from './i18n/types'
import { FAILED_NOTICE } from './session'
import { errorCode, isDeclined, stepText } from './steps'
import type { AssistantPart } from './types'

export const DOCUMENT_CHANGED_TEXT = english['ui.documentChanged']
export const STOPPED_TEXT = english['ui.stopped']

/** A session's notice in the assistant's language. The session words its own in English. */
export function noticeText(t: T, notice: string): string {
  return notice === FAILED_NOTICE ? t('ui.failed') : notice
}

type StepPart = Extract<AssistantPart, { type: 'step' }>

const GLYPHS = { running: '○', done: '✓', error: '!' } as const

/** A step's outcome as the UI shows it: still running, done, or failed (a declined start is not a failure). */
export function stepOutcome(part: StepPart): keyof typeof GLYPHS {
  if (part.phase === 'running') return 'running'
  return errorCode(part.step.result) !== undefined && !isDeclined(part.step.result) ? 'error' : 'done'
}

/** One step line: its glyph and its description, in the chat log and in the in-show callout. */
export function StepLine({ part }: { part: StepPart }) {
  const { t } = useWords()
  const outcome = stepOutcome(part)
  return (
    <p className="ov-assistant-step" data-outcome={outcome}>
      <span className="ov-assistant-glyph" aria-hidden="true">
        {GLYPHS[outcome]}
      </span>
      <span>{stepText(t, part.step, part.phase)}</span>
    </p>
  )
}
