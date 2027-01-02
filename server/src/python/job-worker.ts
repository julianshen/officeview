/**
 * The thread one Python run is prepared in. Reading a large workbook takes
 * time the stream server's own thread must not spend, and the render workers
 * are busy drawing, so each run gets a thread of its own that ends with it.
 * No workbook code runs here either: this thread reads the workbook and
 * talks to the runner service.
 */
import { runPythonJob, type PythonJobResult } from './job'
import type { PythonRunMode } from '../../../src/xlsx/pythonPlan'

export interface PythonJobRequest { bytes: Uint8Array; contentPolicy: 'visible-only' | 'full'; mode: PythonRunMode; runner: string; region?: string }

declare const self: { onmessage: ((event: { data: PythonJobRequest }) => void) | null; postMessage(message: PythonJobResult | { failed: string }): void }

self.onmessage = async (event) => {
  const m = event.data
  try { self.postMessage(await runPythonJob(m.bytes, m.contentPolicy, m.mode, m.runner, m.region ? { region: m.region } : {})) }
  catch (error) { self.postMessage({ failed: error instanceof Error ? error.message : String(error) }) }
}
