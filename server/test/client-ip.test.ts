import { describe, expect, it } from 'bun:test'
import { clientAddress, parseCidrs } from '../src/client-ip'

describe('trusted proxies', () => {
  const trusted = parseCidrs(['10.0.0.0/8', '192.168.1.7', 'fd00::/8'])

  it('with no ranges, or no header, the socket address stands', () => {
    expect(clientAddress('10.1.2.3', '203.0.113.9', [])).toBe('10.1.2.3')
    expect(clientAddress('10.1.2.3', null, trusted)).toBe('10.1.2.3')
    expect(clientAddress('10.1.2.3', '', trusted)).toBe('10.1.2.3')
  })
  it('a peer outside the ranges cannot name its own address', () => {
    expect(clientAddress('203.0.113.50', '198.51.100.1', trusted)).toBe('203.0.113.50')
    expect(clientAddress('192.168.1.8', '198.51.100.1', trusted)).toBe('192.168.1.8')
    expect(clientAddress('unknown', '198.51.100.1', trusted)).toBe('unknown')
  })
  it('reads from the right and stops at the first entry that is not a trusted proxy', () => {
    expect(clientAddress('10.1.2.3', '203.0.113.9', trusted)).toBe('203.0.113.9')
    // The reader put 1.1.1.1 in the header; the gateway appended what it saw.
    expect(clientAddress('10.1.2.3', '1.1.1.1, 203.0.113.9', trusted)).toBe('203.0.113.9')
    expect(clientAddress('10.1.2.3', '1.1.1.1, 203.0.113.9 , 10.9.9.9,192.168.1.7', trusted)).toBe('203.0.113.9')
    expect(clientAddress('192.168.1.7', '2001:DB8::1', trusted)).toBe('2001:db8::1')
  })
  it('a peer reported as an IPv4-mapped IPv6 address matches an IPv4 range, and IPv6 ranges match', () => {
    expect(clientAddress('::ffff:10.1.2.3', '203.0.113.9', trusted)).toBe('203.0.113.9')
    expect(clientAddress('fd12:3456::1', '203.0.113.9', trusted)).toBe('203.0.113.9')
    expect(clientAddress('fe80::1', '203.0.113.9', trusted)).toBe('fe80::1')
  })
  it('a malformed entry, or a header of trusted proxies only, keeps the socket address', () => {
    expect(clientAddress('10.1.2.3', '203.0.113.9, not-an-address', trusted)).toBe('10.1.2.3')
    expect(clientAddress('10.1.2.3', '203.0.113.9, 10.0.0.256', trusted)).toBe('10.1.2.3')
    expect(clientAddress('10.1.2.3', '203.0.113.9, 010.0.0.1', trusted)).toBe('10.1.2.3')
    expect(clientAddress('10.1.2.3', '203.0.113.9,', trusted)).toBe('10.1.2.3')
    expect(clientAddress('10.1.2.3', '10.4.4.4, 10.5.5.5', trusted)).toBe('10.1.2.3')
  })
  it('refuses ranges that are not addresses or have a bad prefix', () => {
    for (const bad of ['10.0.0.0/33', 'fd00::/129', '10.0.0/8', 'proxy.internal', '10.0.0.0/', '10.0.0.0/-1', '1::2::3', 'fe80::1%eth0', '12345::']) expect(() => parseCidrs([bad])).toThrow(/bad address range/)
    expect(parseCidrs(['0.0.0.0/0', '::/0', '::1', '1:2:3:4:5:6:7:8'])).toHaveLength(4)
  })
  it('a forwarded address is recorded in one spelling, however the gateway wrote it', () => {
    const same = ['2001:db8::1', '2001:0db8:0:0:0:0:0:1', '2001:DB8:0000::0001'].map((a) => clientAddress('10.1.2.3', a, trusted))
    expect(new Set(same)).toEqual(new Set(['2001:db8::1']))
    expect(clientAddress('10.1.2.3', '::ffff:203.0.113.9', trusted)).toBe('203.0.113.9')
    expect(clientAddress('10.1.2.3', '2001:db8:0:0:1:0:0:1', trusted)).toBe('2001:db8::1:0:0:1')
    expect(clientAddress('10.1.2.3', '2001:db8:0:1:2:3:4:5', trusted)).toBe('2001:db8:0:1:2:3:4:5')
    expect(clientAddress('10.1.2.3', '1:2:3:4:5:6:0:0', trusted)).toBe('1:2:3:4:5:6::')
    expect(clientAddress('10.1.2.3', '0:0:0:0:0:0:0:2', trusted)).toBe('::2')
  })
  it('a range over an IPv4-mapped address takes its IPv6 prefix', () => {
    const mapped = parseCidrs(['::ffff:10.0.0.0/104'])
    expect(clientAddress('10.200.0.1', '203.0.113.9', mapped)).toBe('203.0.113.9')
    expect(clientAddress('11.0.0.1', '203.0.113.9', mapped)).toBe('11.0.0.1')
    expect(parseCidrs(['::ffff:10.0.0.1'])).toEqual(parseCidrs(['10.0.0.1']))
    // /8 on a mapped address is an IPv6 prefix that does not reach the IPv4 part: refused, not read as 10.0.0.0/8.
    for (const bad of ['::ffff:10.0.0.0/8', '::ffff:10.0.0.0/95', '::ffff:10.0.0.0/129']) expect(() => parseCidrs([bad])).toThrow(/bad address range/)
  })
  it('a /0 range trusts every peer of that family only', () => {
    const all4 = parseCidrs(['0.0.0.0/0'])
    expect(clientAddress('8.8.8.8', '2001:db8::5', all4)).toBe('2001:db8::5')
    expect(clientAddress('2001:db8::1', '203.0.113.9', all4)).toBe('2001:db8::1')
  })
})
