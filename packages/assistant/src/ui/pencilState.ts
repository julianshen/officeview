export type PencilState = 'idle' | 'listening' | 'thinking' | 'working' | 'pointing' | 'done' | 'unsure'

type HeldState = 'pointing' | 'done' | 'unsure'

/** How long each passing state is held before the pencil settles again. */
export const PENCIL_HOLD_MS: Readonly<Record<HeldState, number>> = { pointing: 1500, done: 2000, unsure: 3000 }

export interface PencilMachine {
  readonly state: PencilState
  readonly running: boolean
  /** Tool calls of the running turn that have not finished. */
  readonly steps: number
  readonly typing: boolean
  /** The start-slideshow prompt is up. */
  readonly prompt: boolean
  readonly lastStepFailed: boolean
  /** A passing state and the time it ends; cleared by a `tick` at or after `until`. */
  readonly hold: null | { state: HeldState; until: number }
}

export type PencilEvent =
  | { type: 'typing'; typing: boolean }
  | { type: 'turn-start' }
  | { type: 'step-start' }
  | { type: 'step-end'; at: number; moved: boolean; failed: boolean }
  | { type: 'prompt'; shown: boolean }
  | { type: 'turn-end'; at: number; outcome: 'done' | 'stopped' | 'failed' }
  | { type: 'tick'; at: number }

export const INITIAL_PENCIL: PencilMachine = { state: 'idle', running: false, steps: 0, typing: false, prompt: false, lastStepFailed: false, hold: null }

function stateOf(m: Omit<PencilMachine, 'state'>): PencilState {
  if (m.prompt) return 'pointing'
  if (m.running) {
    if (m.steps > 0) return 'working'
    if (m.hold && m.hold.state !== 'done') return m.hold.state
    return 'thinking'
  }
  if (m.hold) return m.hold.state
  return m.typing ? 'listening' : 'idle'
}

function settle(m: Omit<PencilMachine, 'state'>): PencilMachine {
  return { ...m, state: stateOf(m) }
}

function hold(state: HeldState, at: number): PencilMachine['hold'] {
  return { state, until: at + PENCIL_HOLD_MS[state] }
}

/** The pencil after `event`. Pure: the same machine and event always give the same result. */
export function nextPencil(machine: PencilMachine, event: PencilEvent): PencilMachine {
  switch (event.type) {
    case 'typing':
      return settle({ ...machine, typing: event.typing })
    case 'turn-start':
      return settle({ ...machine, running: true, steps: 0, lastStepFailed: false, hold: null })
    case 'step-start':
      if (!machine.running) return machine
      return settle({ ...machine, steps: machine.steps + 1 })
    case 'step-end': {
      if (!machine.running) return machine
      const steps = Math.max(0, machine.steps - 1)
      if (event.failed) return settle({ ...machine, steps, lastStepFailed: true, hold: hold('unsure', event.at) })
      if (event.moved) return settle({ ...machine, steps, lastStepFailed: false, hold: hold('pointing', event.at) })
      return settle({ ...machine, steps, lastStepFailed: false })
    }
    case 'prompt':
      return settle({ ...machine, prompt: event.shown })
    case 'turn-end': {
      const base = { ...machine, running: false, steps: 0, lastStepFailed: false }
      if (event.outcome === 'stopped') return settle({ ...base, hold: null })
      const unsure = event.outcome === 'failed' || machine.lastStepFailed
      return settle({ ...base, hold: hold(unsure ? 'unsure' : 'done', event.at) })
    }
    case 'tick':
      if (!machine.hold || event.at < machine.hold.until) return machine
      return settle({ ...machine, hold: null })
  }
}
