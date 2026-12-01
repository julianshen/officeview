import { describe, expect, test } from 'bun:test'
import { AdmissionRefused, RenderTimeout, SheetPrepRefused } from '../src/pool'
import { runSheetCopy, type SheetCopyContext } from '../src/sheet/copy-turn'
import type { TextSlot } from '../src/text/ops'

/** A sheet copy turn whose pool job throws `e`: what it answers. */
async function refusedBy(e: unknown) {
  const refused: unknown[] = [], sent: unknown[] = [], records: unknown[] = []
  let tooLarge = 0
  const slot = { copiedParagraphs: 0 } as TextSlot
  const c: SheetCopyContext = {
    slot, reqId: 1, sheetIndex: 0, sheetId: '0', viewGen: 0,
    selection: { ranges: [{ rows: [[0, 0]], cols: [[0, 0]] }] } as SheetCopyContext['selection'],
    view: () => ({ viewGen: 0, sizes: {} as ReturnType<SheetCopyContext['view']>['sizes'] }),
    caps: () => ({ maxParagraphs: null, maxSessionParagraphs: null }),
    job: async () => { throw e },
    record: (r) => { records.push(r) },
    alive: () => true,
    send: (m) => { sent.push(m) },
    refuse: (code) => { refused.push(code) },
    tooLarge: () => { tooLarge++ },
  }
  await runSheetCopy(c)
  return { refused, sent, records, tooLarge, counted: slot.copiedParagraphs }
}

describe('sheet-copy pool failures', () => {
  test('RenderTimeout (the render deadline) is copy-timeout; nothing sent, counted or audited', async () => {
    expect(await refusedBy(new RenderTimeout())).toEqual({ refused: ['copy-timeout'], sent: [], records: [], tooLarge: 0, counted: 0 })
  })
  test('AdmissionRefused stays rate-limited, SheetPrepRefused too-large, any other failure policy-refused', async () => {
    expect((await refusedBy(new AdmissionRefused('session-queue'))).refused).toEqual(['rate-limited'])
    expect((await refusedBy(new SheetPrepRefused('timeout'))).tooLarge).toBe(1)
    expect((await refusedBy(new Error('worker died'))).refused).toEqual(['policy-refused'])
  })
})
