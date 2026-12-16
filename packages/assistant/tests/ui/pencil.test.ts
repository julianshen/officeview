import { describe, expect, it } from 'vitest'
import { INITIAL_PENCIL, nextPencil, PENCIL_HOLD_MS, type PencilEvent, type PencilMachine } from '../../src/ui/index'

function run(events: PencilEvent[], from: PencilMachine = INITIAL_PENCIL): PencilMachine {
  return events.reduce(nextPencil, from)
}

describe('nextPencil', () => {
  it('holds pointing, done and unsure for the ruled times', () => {
    expect(PENCIL_HOLD_MS).toEqual({ pointing: 1500, done: 2000, unsure: 3000 })
  })

  it('is pure: it never changes the machine it is given', () => {
    const before = JSON.stringify(INITIAL_PENCIL)
    nextPencil(INITIAL_PENCIL, { type: 'turn-start' })
    expect(JSON.stringify(INITIAL_PENCIL)).toBe(before)
  })

  it('stays working while any of several overlapping steps runs', () => {
    const m = run([{ type: 'turn-start' }, { type: 'step-start' }, { type: 'step-start' }, { type: 'step-end', at: 0, moved: false, failed: false }])
    expect(m.state).toBe('working')
    expect(run([{ type: 'step-end', at: 0, moved: false, failed: false }], m).state).toBe('thinking')
  })

  it('a hold that expires during a turn returns to thinking, after the turn to idle or listening', () => {
    const pointing = run([{ type: 'turn-start' }, { type: 'step-start' }, { type: 'step-end', at: 100, moved: true, failed: false }])
    expect(pointing.state).toBe('pointing')
    expect(run([{ type: 'tick', at: 1599 }], pointing).state).toBe('pointing')
    expect(run([{ type: 'tick', at: 1600 }], pointing).state).toBe('thinking')
    const done = run([{ type: 'turn-end', at: 0, outcome: 'done' }], pointing)
    expect(done.state).toBe('done')
    expect(run([{ type: 'typing', typing: true }, { type: 'tick', at: 2000 }], done).state).toBe('listening')
  })

  it('a turn whose last step failed ends unsure; a stopped turn goes straight to idle', () => {
    const failedLast = run([{ type: 'turn-start' }, { type: 'step-start' }, { type: 'step-end', at: 0, moved: false, failed: true }, { type: 'turn-end', at: 10, outcome: 'done' }])
    expect(failedLast.state).toBe('unsure')
    expect(failedLast.hold).toEqual({ state: 'unsure', until: 3010 })
    const recovered = run([{ type: 'turn-start' }, { type: 'step-start' }, { type: 'step-end', at: 0, moved: false, failed: true }, { type: 'step-start' }, { type: 'step-end', at: 0, moved: false, failed: false }, { type: 'turn-end', at: 0, outcome: 'done' }])
    expect(recovered.state).toBe('done')
    expect(run([{ type: 'turn-start' }, { type: 'turn-end', at: 0, outcome: 'stopped' }]).state).toBe('idle')
    expect(run([{ type: 'turn-start' }, { type: 'turn-end', at: 0, outcome: 'failed' }]).state).toBe('unsure')
  })

  it('points while the start prompt is up, whatever else runs', () => {
    const m = run([{ type: 'turn-start' }, { type: 'step-start' }, { type: 'prompt', shown: true }])
    expect(m.state).toBe('pointing')
    expect(run([{ type: 'prompt', shown: false }], m).state).toBe('working')
  })

  it('listening only while idle with typing; a new turn clears holds', () => {
    expect(run([{ type: 'typing', typing: true }]).state).toBe('listening')
    expect(run([{ type: 'typing', typing: true }, { type: 'turn-start' }]).state).toBe('thinking')
    const unsure = run([{ type: 'turn-start' }, { type: 'turn-end', at: 0, outcome: 'failed' }])
    expect(run([{ type: 'turn-start' }], unsure)).toMatchObject({ state: 'thinking', hold: null })
  })

  it('ignores step events outside a turn', () => {
    expect(run([{ type: 'step-start' }]).state).toBe('idle')
    expect(run([{ type: 'step-end', at: 0, moved: true, failed: false }]).state).toBe('idle')
  })
})
