/**
 * The reader's address behind a proxy (`OV_TRUSTED_PROXIES`).
 *
 * The audit row and the connection limit per address both use the address the socket reports. Behind a gateway that
 * is the gateway's own address for every reader. `X-Forwarded-For` is believed only when the socket's peer is in a
 * trusted range, and is read from the right: the first entry that is not itself a trusted proxy is the reader.
 * Anything else (no ranges, a peer outside them, a missing or malformed header, every entry trusted) keeps the
 * socket address, so a reader cannot choose the address that is recorded.
 */

export interface Cidr { bits: 32 | 128; base: bigint; mask: bigint }
interface Address { bits: 32 | 128; value: bigint }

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
  if (v6 >> 32n === 0xffffn) return { bits: 32, value: v6 & 0xffffffffn }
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
      if (!/^(0|[1-9]\d{0,2})$/.test(p) || Number(p) > a.bits) throw new Error(`bad address range ${entry}`)
      prefix = Number(p)
    }
    const full = (1n << BigInt(a.bits)) - 1n
    const mask = prefix === 0 ? 0n : (full << BigInt(a.bits - prefix)) & full
    return { bits: a.bits, base: a.value & mask, mask }
  })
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
    if (!within(a, trusted)) return text.toLowerCase()
  }
  return socketIp
}
