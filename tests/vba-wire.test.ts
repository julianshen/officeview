import { expect, it } from 'vitest'
import { Wire } from '../src/worker/vba/wire'
import { dispatchOnce } from '../src/worker/vba/host'

it('bounds the binary transport and rejects extra, truncated and malformed fields', () => {
  const bytes = new Uint8Array(64)
  const writer = new Wire(bytes)
  for (const v of [null, 7.5, false, true, '費用']) writer.scalar(v)
  writer.finish()
  const reader = new Wire(bytes, true)
  expect(() => reader.done()).toThrow()
  expect(Array.from({ length: 5 }, () => reader.value())).toEqual([null, 7.5, false, true, '費用'])
  reader.done()
  expect(() => reader.value()).toThrow()
  expect(() => new Wire(bytes.subarray(0, 16), true)).toThrow()
  expect(() => new Wire(bytes).string('x'.repeat(65))).toThrow()
  expect(() => new Wire(bytes).scalar(NaN)).toThrow()
  expect(() => new Wire(bytes).write(-1)).toThrow()
  bytes.fill(255, 4, 8)
  expect(() => new Wire(bytes, true).text()).toThrow()
})
it('refuses synthetic browser events before even encoding a run', async () => {
  let encoded = false
  const dispatch = (event: MouseEvent) => dispatchOnce(event, true, { run: 1, document: 1, overlay: 0 },
    new AbortController().signal, () => { encoded = true })
  await expect(dispatch(new MouseEvent('click'))).rejects.toThrow('MacroConsentError')
  await expect(dispatch({ isTrusted: true, type: 'click' } as MouseEvent)).rejects.toThrow('MacroConsentError')
  expect(encoded).toBe(false)
})
