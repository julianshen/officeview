const u16 = (n: number) => [n & 255, (n >>> 8) & 255]
export const u32 = (n: number) => [...u16(n), ...u16(n >>> 16)]
const text = (s: string) => Array.from(s, c => c.charCodeAt(0))
const wide = (s: string) => text(s).flatMap(u16)
const record = (tag: number, bytes: number[] = []) => [...u16(tag), ...u32(bytes.length), ...bytes]
function literals(data: number[], trailingFlag = false) {
  const chunk: number[] = []
  for (let i = 0; i < data.length; i += 8) chunk.push(0, ...data.slice(i, i + 8))
  if (trailingFlag) {
    if (!data.length || data.length % 8) throw Error('A trailing flag needs a full token group')
    chunk.push(0)
  }
  return [1, ...u16(0xb000 + chunk.length - 1), ...chunk]
}

// Unlocked metadata from XlsxWriter's examples/vbaProject.bin. All streams,
// records and module text are synthetic. Nothing opens Office.
export const metadata = [
  'ID="{8D807122-0657-42C8-BC6F-4B5FD08031C9}"', 'Document=Book/&H00000000',
  'CMG="DBD966ECE4F0E4F0E4F0E4F0"', 'DPB="5557E86E18E919E919E9"', 'GC="CFCD72F0961011111111EE"', '',
].join('\r\n')
export const code = "Private Sub Workbook_Open()\r\n' café <i>sample</i>\r\nEnd Sub\r\n"
export function fixture(project = metadata, offset = 3, cp = 1252, standard?: string, padded?: 'dir' | 'module') {
  const dir = literals([
    ...record(1, u32(1)), ...record(2, u32(1033)), ...record(0x14, u32(1033)), ...record(3, u16(cp)),
    // An optional name record aligns the directory to eight literal tokens.
    ...(padded === 'dir' ? record(4, text('Demo12')) : []),
    ...record(9, u32(0)), ...u16(0), ...record(15, u16(1)), ...record(0x13, u16(0)),
    ...record(0x19, text('Book')), ...record(0x47, wide('Book')), ...record(0x1a, text('Data')), ...record(0x32, wide('Data')),
    ...record(0x1c), ...record(0x48), ...record(0x31, u32(offset)), ...record(0x1e, u32(0)), ...record(0x2c, u16(0)),
    ...record(standard ? 0x21 : 0x22), ...record(0x2b), ...record(0x10),
  ], padded === 'dir')
  const bytes = new Uint8Array(7 * 512)
  const put = (at: number, n: number) => bytes.set(u32(n), at)
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  bytes.set([3, 0, 254, 255, 9, 0, 6, 0], 26)
  put(44, 1); put(48, 1); put(56, 4096); put(60, 3); put(64, 1); put(68, -2)
  bytes.fill(255, 80, 1024)
  ;[-3, 2, -2, -2, 5, -2].forEach((n, i) => put(512 + 4 * i, n))
  function entry(id: number, name: string, kind: number, start: number, size: number, right = -1, child = -1) {
    const p = 1024 + id * 128
    bytes.set(wide(name), p)
    bytes[p + 64] = name.length * 2 + 2
    bytes[p + 66] = kind
    put(p + 68, -1); put(p + 72, right); put(p + 76, child)
    put(p + 116, start); put(p + 120, size)
  }
  entry(0, 'Root Entry', 5, 4, 1024, -1, 1)
  entry(2, 'VBA', 1, 0, 0, -1, 3)
  let next = 0
  function stream(id: number, name: string, data: number[], right = -1) {
    entry(id, name, 2, data.length ? next : -2, data.length, right)
    bytes.set(data, 2560 + next * 64)
    for (let p = 0; p < data.length; p += 64, next++) put(2048 + next * 4, p + 64 >= data.length ? -2 : next + 1)
  }
  stream(1, 'PROJECT', text(project), 2)
  stream(3, 'dir', dir, 4)
  stream(4, 'Data', [42, 42, 42, ...literals(text(standard ?? code), padded === 'module')])
  return bytes
}
