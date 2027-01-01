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
  return {
    decode(bytes: Uint8Array) {
      let text = '', run = 0, i = 0
      // Printable ASCII and trusted pairs wait in bytes[run, i) and are decoded together.
      const flush = (next: string) => {
        if (i > run) try { text += base.decode(bytes.subarray(run, i)) } catch { check(false) }
        text += next
      }
      while (i < bytes.length) {
        const lead = bytes[i]
        const single = page.single[lead]
        if (single !== undefined) { flush(single); run = ++i; continue }
        if (lead < 0x80) {
          // The platform decoders disagree about some control bytes, such as 1A, so those never reach them.
          if ((lead >= 0x20 && lead < 0x7f) || lead === 9 || lead === 10 || lead === 13) i++
          else { flush(String.fromCharCode(lead)); run = ++i }
          continue
        }
        const index = cell(lead, bytes[i + 1])
        check(index >= 0)
        if (trusted.has(lead)) { i += 2; continue }
        let row = rows.get(lead)
        if (!row) rows.set(lead, row = (page.rows[lead] ?? '').split(','))
        check(row[index])
        flush(row[index])
        run = i += 2
      }
      flush('')
      return text
    },
  }
}
