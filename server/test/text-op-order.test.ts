/**
 * Request order for the ops a newer one supersedes (search, select, sheet-find): the newest request on a socket wins,
 * whichever request's token check settles first. Token checks run on the runtime's crypto threads and can settle out of
 * order (about 1 pair in 200 on an idle machine), which once let an older request supersede the newer one.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { Client, delayNextTokenCheck, disposePool, start } from './harness'

afterAll(async () => { await disposePool() })

async function session(o: Parameters<typeof start>[0] = {}) {
  const h = await start(o), c = new Client(h.url)
  const m = await c.hello(); await c.ready()
  return { c, m, stop: () => { c.close(); h.stop() } }
}
const of = (c: Client, reqId: number) => c.msgs.filter((x) => 'text' in x && x.text.reqId === reqId).map((x) => (x as { text: Record<string, unknown> }).text)

describe('a newer request wins when the older one\'s token check settles last', () => {
  test('search: the older search is answered superseded and never runs', async () => {
    const { c, m, stop } = await session()
    const restore = delayNextTokenCheck(150)
    try {
      c.send({ reqId: 40, type: 'search', token: m.session.token, query: 'subtitle' })
      const newer = await c.text({ reqId: 41, type: 'search', query: 'subtitle' })
      expect(newer.end).toEqual({ reqId: 41, type: 'search-done', total: 1, truncated: false })
      await c.next((x) => 'text' in x && x.text.reqId === 40, 2_000).then((x) => c.msgs.unshift(x))
      await Bun.sleep(200)
      expect(of(c, 40)).toEqual([{ reqId: 40, type: 'search-done', total: 0, truncated: true }])
    } finally { restore(); stop() }
  }, 60_000)

  test('select: the older select gets no answer and the newer one is answered', async () => {
    const { c, m, stop } = await session({ policy: { copy: { maxParagraphs: 1_000 } } })
    const restore = delayNextTokenCheck(150)
    try {
      c.send({ reqId: 50, type: 'select', token: m.session.token, range: { all: true } })
      const newer = await c.text({ reqId: 51, type: 'select', range: { all: true } }, { partial: [] })
      expect(newer.end).toMatchObject({ reqId: 51, type: 'select-result' })
      await Bun.sleep(400)
      expect(of(c, 50)).toEqual([])
    } finally { restore(); stop() }
  }, 60_000)
})
