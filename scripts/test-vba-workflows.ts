import { closeSync, constants, fstatSync, openSync, readSync } from 'node:fs'
import { scoreWorkflows } from './vba-workflows'

// Fixed-size local data only. Avoid echoing paths and parser errors, which
// can include snippets of an owner's file.
function read(path: string) {
  const fd = openSync(path, constants.O_RDONLY | constants.O_NONBLOCK | constants.O_NOFOLLOW)
  try {
    const file = fstatSync(fd)
    if (!file.isFile() || !file.size || file.size > 8 * 1024 * 1024) throw Error()
    const bytes = Buffer.alloc(file.size)
    let n = 0
    while (n < bytes.length) {
      const count = readSync(fd, bytes, n, bytes.length - n, null)
      if (!count) throw Error()
      n += count
    }
    if (fstatSync(fd).size !== n) throw Error()
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes)
  } finally { closeSync(fd) }
}

const args = process.argv.slice(2)
if (!args.length || args.length > 3) {
  console.error('Usage: bun scripts/test-vba-workflows.ts plan.json [officeview.json [owner.json]]')
  process.exitCode = 1
} else {
  try {
    const report = scoreWorkflows(read(args[0]), args.length > 1 ? JSON.parse(read(args[1])) : undefined,
      args.length > 2 ? JSON.parse(read(args[2])) : undefined)
    console.log(JSON.stringify(report, null, 2))
    const { eligible, different, missing, unsupported, resource } = report.total
    if (different) process.exitCode = 1
    else if (!eligible || missing || unsupported || resource) process.exitCode = 2
  } catch (error) {
    console.error(error instanceof Error && /^Invalid workflow evidence: [a-z ]+$/.test(error.message)
      ? error.message : 'Could not read workflow evidence. Supply regular UTF-8 JSON files of at most 8 MiB each.')
    process.exitCode = 1
  }
}
