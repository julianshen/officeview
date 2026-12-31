import { constants, openSync, fstatSync, readSync, closeSync } from 'node:fs'
import { runnerImport } from 'vite'

// Use the same TypeScript field initialization order as the worker build.
// The only loaded code is this fixed project module, never an input path.
const { module: { scanBytes, scanVba } } = await runnerImport<typeof import('./vba-scan')>(
  './scripts/vba-scan.ts', { configFile: false, envFile: false },
)

async function scanFile(path: string) {
  const fd = openSync(path, constants.O_RDONLY | constants.O_NONBLOCK | constants.O_NOFOLLOW)
  try {
    const info = fstatSync(fd)
    if (!info.isFile()) return { status: 'not-file' }
    if (info.size > scanBytes) return { status: 'file-limit' }
    const bytes = new Uint8Array(info.size)
    let offset = 0
    while (offset < bytes.length) {
      const n = readSync(fd, bytes, offset, bytes.length - offset, null)
      if (!n) return { status: 'short-read' }
      offset += n
    }
    if (fstatSync(fd).size !== info.size) return { status: 'file-changed' }
    return scanVba(bytes)
  } finally { closeSync(fd) }
}

const paths = process.argv.slice(2)
if (!paths.length || paths.length > 256) {
  console.error('Usage: bun run scan:macros <1 to 256 explicit local Office file paths>')
  process.exit(2)
}
for (const [index, path] of paths.entries()) {
  const result = await scanFile(path).catch(() => ({ status: 'read-error' }))
  console.log(JSON.stringify({ schema: 1, index, ...result }))
  if (['scan-error', 'read-error', 'not-file', 'file-limit', 'file-changed', 'short-read', 'incomplete'].includes(result.status))
    process.exitCode = 1
}
