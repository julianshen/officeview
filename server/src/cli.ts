#!/usr/bin/env bun
/**
 * The `officeview-server` command.
 *
 *   officeview-server [serve] [--demo] [--port N] [--origin …] [--doc-dir …]   start the stream server (the default)
 *   officeview-server check [--json] [the serve arguments]                      look at the settings and the host, and exit
 *   officeview-server detect --image … --doc … --page N --audit-db …           trace a leaked picture to a session
 *   officeview-server version
 *
 * Settings are environment variables (`server/README.md`).
 */
import { checkText, runCheck } from './check'
import { serve } from './main'
import { SERVER_VERSION } from './version'
import { runDetect } from '../scripts/detect'

const USAGE = `usage: officeview-server [serve|check|detect|version] [arguments]

  serve    start the stream server (the default)
  check    look at the settings, fonts, ffmpeg and the audit store, and exit (0: it would start)
  detect   trace a leaked picture of a page to the session that was shown it
  version  print the version`

export async function runCli(argv: readonly string[]): Promise<void> {
  const [first, ...rest] = argv
  if (first === undefined || first.startsWith('--') && first !== '--help' && first !== '--version') return serve(argv)
  switch (first) {
    case 'serve': return serve(rest)
    case 'check': {
      const json = rest.includes('--json')
      const report = await runCheck(rest.filter((a) => a !== '--json'))
      console.log(json ? JSON.stringify(report) : checkText(report))
      process.exit(report.ok ? 0 : 1)
    }
    case 'detect': return runDetect(rest)
    case 'version': case '--version': console.log(SERVER_VERSION); return
    case 'help': case '--help': case '-h': console.log(USAGE); return
    default:
      console.error(`officeview-server: unknown command ${first}\n${USAGE}`)
      process.exit(2)
  }
}

if (import.meta.main) await runCli(process.argv.slice(2))
