/** Bounds-checked big-endian reads over font bytes. Any out-of-range read throws `FontReadError`. */
export class FontReadError extends Error {}

export class Reader {
  constructor(readonly bytes: Uint8Array, readonly start = 0, readonly end = bytes.length) {}

  get length(): number {
    return this.end - this.start
  }

  private at(offset: number, size: number): number {
    if (!Number.isInteger(offset) || offset < 0 || offset + size > this.end - this.start) throw new FontReadError(`read of ${size} at ${offset} past ${this.end - this.start}`)
    return this.start + offset
  }

  u8(offset: number): number {
    return this.bytes[this.at(offset, 1)]
  }

  u16(offset: number): number {
    const i = this.at(offset, 2)
    return (this.bytes[i] << 8) | this.bytes[i + 1]
  }

  i16(offset: number): number {
    const value = this.u16(offset)
    return value & 0x8000 ? value - 0x10000 : value
  }

  u32(offset: number): number {
    const i = this.at(offset, 4)
    return ((this.bytes[i] << 24) >>> 0) + ((this.bytes[i + 1] << 16) | (this.bytes[i + 2] << 8) | this.bytes[i + 3])
  }

  i32(offset: number): number {
    return this.u32(offset) | 0
  }

  tag(offset: number): string {
    const i = this.at(offset, 4)
    return String.fromCharCode(this.bytes[i], this.bytes[i + 1], this.bytes[i + 2], this.bytes[i + 3])
  }

  /** A reader over [offset, offset + length) of this one. */
  sub(offset: number, length: number = this.length - offset): Reader {
    if (!Number.isInteger(length) || length < 0) throw new FontReadError(`bad length ${length}`)
    const from = this.at(offset, length)
    return new Reader(this.bytes, from, from + length)
  }
}
