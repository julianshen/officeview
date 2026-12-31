import { check } from './compound'

// MS-OVBA §2.4.1. The caller supplies a single bounded output arena, reused
// across modules. Back references can overlap but cannot cross chunks.
export function decompress(input: Uint8Array, out: Uint8Array, mode: 'strict' | 'view' = 'strict') {
  check(input[0] === 1)
  let p = 1, n = 0
  for (let chunks = 0; p < input.length; chunks++) {
    check(chunks < 4096, 'limit')
    check(p + 2 <= input.length)
    const header = input[p] | input[p + 1] << 8
    const end = p + (header & 4095) + 3
    check((header & 0x7000) === 0x3000 && end <= input.length)
    p += 2
    if (!(header & 0x8000)) {
      check(end - p === 4096)
      check(n + 4096 <= out.length, 'limit')
      out.set(input.subarray(p, end), n)
      p = end
      n += 4096
      continue
    }
    const start = n
    while (p < end) {
      const flags = input[p++]
      // Some Office streams end with one unused zero flag after a full
      // group. It emits no bytes. MS-OVBA §2.4.1.1.7 requires at least one
      // token, so never accept it during execution discovery.
      if (mode === 'view' && flags === 0 && p === end && end === input.length && n > start) break
      check(p < end)
      for (let bit = 1; bit <= 128 && p < end; bit <<= 1) {
        const offset = n - start
        check(offset < 4096)
        if (!(flags & bit)) {
          check(n < out.length, 'limit')
          out[n++] = input[p++]
          continue
        }
        check(p + 2 <= end && offset > 0)
        const token = input[p] | input[p + 1] << 8
        p += 2
        const shift = 16 - Math.max(4, Math.ceil(Math.log2(offset)))
        const distance = (token >>> shift) + 1, length = (token & ((1 << shift) - 1)) + 3
        check(distance <= offset && offset + length <= 4096)
        check(n + length <= out.length, 'limit')
        for (let i = 0; i < length; i++, n++) out[n] = out[n - distance]
      }
    }
    check(p === input.length || n - start === 4096)
  }
  return out.subarray(0, n)
}
