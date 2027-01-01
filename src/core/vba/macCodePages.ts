import { check } from './compound'
import { MAC_PAGES } from './macCodePages.data'

// The Mac's own East Asian encodings: Japanese 10001, Traditional Chinese 10002,
// Korean 10003 and Simplified Chinese 10008. Excel for Mac saves VBA text in the
// one its language uses, and no browser decodes any of them by name. Each is a
// standard double-byte set with Apple's single bytes and symbol rows. The rows a
// platform decoder reads as macOS does go to it; the rest are spelled out in the
// generated tables (validation/vba-native/2027-01-01/V62.md).
export function macDecoder(cp: number) {
  const page = MAC_PAGES[cp]
  if (!page) return undefined
  const base = new TextDecoder(page.base, { fatal: true })
  const trusted = new Set(page.trusted)
  const rows = new Map<number, string[]>()
  // Where a trail byte falls among the valid ones for its lead byte, or -1.
  function cell(lead: number, trail: number) {
    const ranges = page.trail.find(([first, last]) => lead >= first && lead <= last)
    let index = 0
    for (let i = 2; ranges && i < ranges.length; i += 2) {
      if (trail >= ranges[i] && trail <= ranges[i + 1]) return index + trail - ranges[i]
      index += ranges[i + 1] - ranges[i] + 1
    }
    return -1
  }
  const ascii = new TextDecoder()
  return {
    decode(bytes: Uint8Array) {
      let text = '', i = 0
      while (i < bytes.length) {
        const start = i, lead = bytes[i]
        const single = page.single[lead]
        if (single !== undefined) { text += single; i++; continue }
        if (lead < 0x80) {
          // The platform decoders disagree about control bytes, so ASCII never reaches them.
          while (bytes[i] < 0x80 && page.single[bytes[i]] === undefined) i++
          text += ascii.decode(bytes.subarray(start, i))
          continue
        }
        if (trusted.has(lead)) {
          while (trusted.has(bytes[i])) { check(cell(bytes[i], bytes[i + 1]) >= 0); i += 2 }
          try { text += base.decode(bytes.subarray(start, i)) } catch { check(false) }
          continue
        }
        const index = cell(lead, bytes[i + 1])
        check(index >= 0)
        let row = rows.get(lead)
        if (!row) rows.set(lead, row = (page.rows[lead] ?? '').split(','))
        check(row[index])
        text += row[index]
        i += 2
      }
      return text
    },
  }
}
