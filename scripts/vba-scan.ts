// Offline source triage. No document model, formula evaluation, interpreter,
// dispatch or Office application. A successful bind says nothing about data.
import { createHash } from 'node:crypto'
import { detectMacros, type MacroHostKind } from '../src/core/macros'
import { MAX_PROJECT, VbaError } from '../src/core/vba/compound'
import { readProject } from '../src/core/vba/source'
import { OfficePackage, boundedBytes } from '../src/core/zip'
import { Excel } from '../src/worker/vba/excel'
import { Parser } from '../src/worker/vba/parser'
import { Program } from '../src/worker/vba/program'
import { Scalars } from '../src/worker/vba/scalars'
import { LIMIT, MacroError, Syntax } from '../src/worker/vba/syntax'
import { Wire } from '../src/worker/vba/wire'
import { discoverProcedures } from '../src/xlsx/vba/discovery'

export const scanBytes = 32 * 1024 * 1024
const main: Record<MacroHostKind, string> = {
  docx: 'word/document.xml', pptx: 'ppt/presentation.xml', xlsx: 'xl/workbook.xml',
}

// Only Excel's static name and member resolution are needed. No worksheet
// contents, even cached values, are supplied to the adapter.
function sheet(s: Syntax) {
  const w = new Wire(new Uint8Array(128))
  w.write(1); w.write(0); w.string('Sheet', 128); w.write(0)
  w.finish()
  return new Excel(s, new Scalars(s), new Wire(w.bytes, true))
}
function noRead(): never { throw new Error('Unexpected range access during binding') }
const ranges = { rows: noRead, cols: noRead, value: noRead }

function bind({ modules, choices }: ReturnType<typeof discoverProcedures>) {
  const source = modules.map(module => new TextEncoder().encode(module.text))
  const memory = new ArrayBuffer(LIMIT.memory)
  const deadline = performance.now() + 5000
  const entries = []
  for (const [ordinal, { index, name, fn, rangeArgs }] of choices.entries()) {
    if (performance.now() >= deadline) break
    // Binding mutates the syntax tables. Never let a previous root's types,
    // references or reachable procedures affect a later one.
    new Uint8Array(memory).fill(0)
    const s = new Syntax(Math.min(deadline, performance.now() + 2000), memory)
    const parser = new Parser(s)
    const entry = { ordinal, module: index, kind: fn ? 'function' : 'sub' }
    let phase = 'parse'
    try {
      for (const bytes of source) parser.module(bytes)
      phase = 'bind'
      const program = new Program(s, fn, fn ? undefined : sheet(s), rangeArgs?.some(Boolean) ? ranges : undefined)
      program.bind(index, name)
      entries.push({ ...entry, status: 'bound' })
    } catch (error) {
      if (!(error instanceof MacroError)) throw error
      const { fault, feature, module, start, end } = error
      // The lexer and binder supply closed diagnostics, never source excerpts.
      const refusal = { phase, fault, feature, module, start, end }
      // The worker parses the entire standard module inventory for every
      // request. One parse failure blocks every root, including unrelated ones.
      if (performance.now() >= deadline) break
      if (phase === 'parse') return { status: 'parse-refused', candidates: choices.length, refusal, entries }
      entries.push({ ...entry, status: 'refused', refusal })
    }
  }
  return { status: entries.length === choices.length ? 'analyzed' : 'incomplete',
    candidates: choices.length, entries, unexamined: choices.length - entries.length }
}

async function inspect(bytes: Uint8Array) {
  const pkg = await OfficePackage.load(bytes)
  const hosts = (Object.keys(main) as MacroHostKind[]).filter(h => pkg.has(main[h]))
  if (hosts.length !== 1) return { status: 'unknown-package' }
  const host = hosts[0]
  const macros = await detectMacros(pkg, host) ?? []
  const inventory = { host, projects: macros.filter(m => m.kind === 'vba').length,
    xlm: macros.filter(m => m.kind === 'xlm').length, signaturePresent: macros.some(m => m.signed) }
  if (!inventory.projects) return { ...inventory, status: 'no-vba' }
  if (inventory.projects !== 1) return { ...inventory, status: 'ambiguous-project' }
  const project = macros.find(m => m.kind === 'vba')!
  const file = pkg.entry(project.part)
  if (!file || project.bytes > MAX_PROJECT) return { ...inventory, status: 'unavailable' }
  let data, view
  try {
    data = await boundedBytes(file, MAX_PROJECT)
    view = readProject(data)
  } catch (e) {
    return { ...inventory, status: 'unreadable', reason: e instanceof VbaError ? e.code : 'project-read' }
  }
  if (view.protected) return { ...inventory, status: 'protected-or-unknown' }
  const source = { ...inventory, modules: view.modules.map(m => ({ kind: m.kind,
    automaticHints: m.automatic.length, bytes: new TextEncoder().encode(m.text).length })) }
  if (host !== 'xlsx' || inventory.xlm) return { ...source, status: 'source-only' }
  let strict
  try { strict = readProject(data, true) } catch { return { ...source, status: 'identity-refused' } }
  if (strict.protected) return { ...inventory, status: 'protected-or-unknown' }
  let menu
  try { menu = discoverProcedures(strict) } catch { return { ...source, status: 'inventory-refused' } }
  if (!menu.choices.length) return { ...source, status: 'no-candidates' }
  return { ...source, ...bind(menu) }
}

export async function scanVba(bytes: Uint8Array) {
  if (bytes.length > scanBytes) return { status: 'file-limit' }
  const sha256 = createHash('sha256').update(bytes).digest('hex')
  try { return { sha256, ...await inspect(bytes) } }
  catch { return { sha256, status: 'scan-error' } }
}
