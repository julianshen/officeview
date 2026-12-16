import type { DocumentTools } from '../types'

/** One tool call of an assistant turn: the result as the tools returned it (already capped by them). */
export type AssistantStep = { tool: string; input: unknown; result: unknown }

/** The conversation as the agent sees it in `history`. */
export type AssistantMessage =
  | { role: 'user'; text: string }
  | { role: 'assistant'; text: string; steps: AssistantStep[]; status: 'done' | 'stopped' | 'failed' }
  | { role: 'event'; event: 'document-changed' }

export interface AgentTurn {
  message: string
  /** Earlier turns only, oldest first. */
  history: readonly AssistantMessage[]
  /** This turn's tools. After the turn ends, calls through them answer `{ error: 'stopped' }`. */
  tools: DocumentTools
  /** Aborts when the person presses Stop or the assistant goes away. */
  signal: AbortSignal
}

export type Agent = (turn: AgentTurn) => AsyncIterable<string> | Promise<string>

/** A piece of an assistant turn, in the order it happened. A running step has no result yet. */
export type AssistantPart = { type: 'text'; text: string } | { type: 'step'; step: AssistantStep; phase: 'running' | 'done' }

export type TurnStatus = 'running' | 'done' | 'stopped' | 'failed'

/**
 * The conversation as the UI shows it: the history shape plus, on an assistant turn, its ordered parts, a `running`
 * status for the turn under way, and `notice` (the fixed failure text) on a failed turn.
 */
export type SessionMessage =
  | { role: 'user'; text: string }
  | { role: 'assistant'; text: string; steps: AssistantStep[]; parts: AssistantPart[]; status: TurnStatus; notice?: string }
  | { role: 'event'; event: 'document-changed' }
