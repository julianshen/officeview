/**
 * The reader's address behind a proxy (`OV_TRUSTED_PROXIES`).
 *
 * The audit row and the connection limit per address both use the address the socket reports. Behind a gateway that
 * is the gateway's own address for every reader. `X-Forwarded-For` is believed only when the socket's peer is in a
 * trusted range, and is read from the right: the first entry that is not itself a trusted proxy is the reader.
 * Anything else (no ranges, a peer outside them, a missing or malformed header, every entry trusted) keeps the
 * socket address, so a reader cannot choose the address that is recorded. A forwarded address is returned in one
 * canonical spelling, so the same reader is one entry in the limit and the audit however a gateway writes it.
 */

export interface Cidr { bits: 32 | 128; base: bigint; mask: bigint }
interface Address { bits: 32 | 128; value: bigint; /** Written as `::ffff:a.b.c.d`. */ mapped?: true }

function parseV4(s: string): bigint | undefined {
  const parts = s.split('.')
  if (parts.length !== 4) return undefined
  let v = 0n
  for (const p of parts) {
    if (!/^(0|[1-9]\d{0,2})$/.test(p)) return undefined
    const n = Number(p)
    if (n > 255) return undefined
    v = (v << 8n) | BigInt(n)
  }
  return v
}

function parseV6(s: string): bigint | undefined {
  if (s.includes('%')) return undefined
  let text = s
  // A dotted quad in the last 32 bits (`::ffff:10.0.0.1`).
  const lastColon = text.lastIndexOf(':')
  if (lastColon !== -1 && text.slice(lastColon + 1).includes('.')) {
    const q = parseV4(text.slice(lastColon + 1))
    if (q === undefined) return undefined
    text = `${text.slice(0, lastColon + 1)}${(q >> 16n).toString(16)}:${(q & 0xffffn).toString(16)}`
  }
  const halves = text.split('::')
  if (halves.length > 2) return undefined
  const groups = (h: string): string[] | undefined => {
    if (h === '') return []
    const g = h.split(':')
    return g.every((x) => /^[0-9a-fA-F]{1,4}$/.test(x)) ? g : undefined
  }
  const head = groups(halves[0]!), tail = halves.length === 2 ? groups(halves[1]!) : []
  if (!head || !tail) return undefined
  const missing = 8 - head.length - tail.length
  if (halves.length === 2 ? missing < 1 : missing !== 0) return undefined
  const all = [...head, ...Array<string>(halves.length === 2 ? missing : 0).fill('0'), ...tail]
  let v = 0n
  for (const g of all) v = (v << 16n) | BigInt(parseInt(g, 16))
  return v
}

/** An IPv4 or IPv6 address; an IPv4-mapped IPv6 address (`::ffff:a.b.c.d`) counts as that IPv4 address. */
function parseAddress(s: string): Address | undefined {
  const v4 = parseV4(s)
  if (v4 !== undefined) return { bits: 32, value: v4 }
  if (!s.includes(':')) return undefined
  const v6 = parseV6(s)
  if (v6 === undefined) return undefined
  if (v6 >> 32n === 0xffffn) return { bits: 32, value: v6 & 0xffffffffn, mapped: true }
  return { bits: 128, value: v6 }
}

/** `10.0.0.0/8`, `fd00::/8`, or a bare address (its full length). Throws on anything else. */
export function parseCidrs(entries: readonly string[]): Cidr[] {
  return entries.map((entry) => {
    const slash = entry.indexOf('/')
    const a = parseAddress(slash === -1 ? entry : entry.slice(0, slash))
    if (!a) throw new Error(`bad address range ${entry}`)
    let prefix: number = a.bits
    if (slash !== -1) {
      const p = entry.slice(slash + 1)
      // A range written over an IPv4-mapped address has an IPv6 prefix: its first 96 bits are the mapping.
      const written = a.mapped ? 128 : a.bits, lead = written - a.bits
      if (!/^(0|[1-9]\d{0,2})$/.test(p) || Number(p) > written || Number(p) < lead) throw new Error(`bad address range ${entry}`)
      prefix = Number(p) - lead
    }
    const full = (1n << BigInt(a.bits)) - 1n
    const mask = prefix === 0 ? 0n : (full << BigInt(a.bits - prefix)) & full
    return { bits: a.bits, base: a.value & mask, mask }
  })
}

/** Dotted quad, or RFC 5952 IPv6: lower case, no leading zeros, the longest run of two or more zero groups as `::`. */
function canonical(a: Address): string {
  if (a.bits === 32) return [24n, 16n, 8n, 0n].map((s) => ((a.value >> s) & 0xffn).toString()).join('.')
  const groups = Array.from({ length: 8 }, (_, i) => Number((a.value >> BigInt(112 - 16 * i)) & 0xffffn))
  let best = -1, bestLen = 0
  for (let i = 0; i < 8;) {
    if (groups[i] !== 0) { i++; continue }
    let j = i
    while (j < 8 && groups[j] === 0) j++
    if (j - i > bestLen) { best = i; bestLen = j - i }
    i = j
  }
  const hex = (g: number[]) => g.map((x) => x.toString(16)).join(':')
  return bestLen < 2 ? hex(groups) : `${hex(groups.slice(0, best))}::${hex(groups.slice(best + bestLen))}`
}

const within = (a: Address, ranges: readonly Cidr[]) => ranges.some((r) => r.bits === a.bits && (a.value & r.mask) === r.base)

/** The address to record and to limit by: see the file comment. `forwardedFor` is the `X-Forwarded-For` value. */
export function clientAddress(socketIp: string, forwardedFor: string | null, trusted: readonly Cidr[]): string {
  if (!trusted.length || !forwardedFor) return socketIp
  const peer = parseAddress(socketIp)
  if (!peer || !within(peer, trusted)) return socketIp
  const entries = forwardedFor.split(',')
  for (let i = entries.length - 1; i >= 0; i--) {
    const text = entries[i]!.trim()
    const a = parseAddress(text)
    if (!a) return socketIp
    if (!within(a, trusted)) return canonical(a)
  }
  return socketIp
}
