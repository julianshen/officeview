// Offline comparison only. Input is an evaluator's frozen JSON plan and
// observations. No Office files, interpreter, browser, or executable source.
import { createHash } from 'node:crypto'
import { isDeepStrictEqual } from 'node:util'

type RecordOf<T> = Record<string, T>
const policies = ['eligible', 'automatic', 'external', 'persistence'] as const
const kinds = ['number', 'currency', 'text', 'boolean', 'error', 'blank', 'date'] as const
type Kind = typeof kinds[number]
type Cell = { kind: Kind; value: unknown; display: string }
type Case = {
  id: string; workflow: string; family: string; track: 'button' | 'function'
  heldOut: boolean; policy: typeof policies[number]
  inputSha256: string; sourceSha256: string
  selection: string; action: string; dateSystem: '1900' | '1904'
  targets: RecordOf<{ kind: Kind; tolerance: number }>; controls: RecordOf<Cell>
}
type Result = { status: 'observed'; cells: RecordOf<Cell>; unexpectedEffects: boolean }
  | { status: 'resource' | 'unsupported'; unexpectedEffects: boolean }

function check(ok: unknown, issue: string): asserts ok {
  if (!ok) throw Error('Invalid workflow evidence: ' + issue)
}
function object(x: unknown, keys?: string[]): asserts x is RecordOf<unknown> {
  check(x && typeof x === 'object' && !Array.isArray(x), 'object')
  if (keys) check(isDeepStrictEqual(Object.keys(x).sort(), keys.sort()), 'fields')
}
function id(s: unknown) {
  check(typeof s === 'string' && /^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$/.test(s), 'identifier')
}
function digest(s: unknown) {
  check(typeof s === 'string' && /^[a-f0-9]{64}$/.test(s), 'digest')
}
function address(key: unknown) {
  const m = typeof key === 'string' && /^([^\x00-\x1f]{1,31})!([A-Z]{1,3})([1-9]\d{0,6})$/.exec(key)
  check(m && (m[2].length < 3 || m[2] <= 'XFD') && Number(m[3]) <= 1048576, 'cell address')
}
function cells(map: unknown, targets = false) {
  object(map)
  for (const [key, cell] of Object.entries(map)) {
    address(key)
    object(cell, targets ? ['kind','tolerance'] : ['kind','value','display'])
    check(kinds.includes(cell.kind as Kind), 'kind')
    if (targets) {
      const n = cell.tolerance
      check(typeof n === 'number' && Number.isFinite(n) && n >= 0 && (n === 0 || cell.kind === 'number'), 'tolerance')
      continue
    }
    const v = cell.value
    check(typeof cell.display === 'string' && cell.display.length <= 32768, 'display')
    // Currency is an exact signed 4-place string. A JSON double would lose
    // distinct ten-thousandths at large magnitudes.
    check(cell.kind === 'currency' ? typeof v === 'string' && /^-?(0|[1-9]\d{0,14})\.\d{4}$/.test(v)
      : cell.kind === 'blank' ? v === null : cell.kind === 'boolean' ? typeof v === 'boolean'
      : cell.kind === 'text' || cell.kind === 'error' ? typeof v === 'string' && v.length <= 32768
      : Number.isFinite(v), 'typed value')
  }
}
function validateCase(c: unknown): asserts c is Case {
  object(c, ['id','workflow','family','track','heldOut','policy','inputSha256','sourceSha256',
    'dateSystem','selection','action','targets','controls'])
  id(c.id); id(c.workflow); id(c.family)
  digest(c.inputSha256); digest(c.sourceSha256)
  check((c.track === 'button' || c.track === 'function') && policies.includes(c.policy as Case['policy'])
    && typeof c.heldOut === 'boolean', 'scope')
  address(c.selection)
  check((c.dateSystem === '1900' || c.dateSystem === '1904') && typeof c.action === 'string'
    && c.action.trim() && c.action.length <= 256, 'action')
  object(c.targets); object(c.controls)
  cells(c.targets, true); cells(c.controls)
  const targets = Object.keys(c.targets), controls = Object.keys(c.controls)
  const all = targets.concat(controls)
  check(c.policy !== 'eligible' || (targets.length && controls.length), 'coverage')
  check(new Set(all.map(k => k.toUpperCase())).size === all.length, 'duplicate address')
}

function observations(raw: unknown, source: string, environment: unknown, sha: string, ids: Map<string,Case>) {
  const rows = new Map<string, Result>()
  if (raw === undefined) return rows
  object(raw, ['source','planSha256','environment','cases'])
  check(raw.source === source && raw.planSha256 === sha && isDeepStrictEqual(raw.environment, environment), 'capture identity')
  check(Array.isArray(raw.cases) && raw.cases.length <= ids.size, 'capture size')
  for (const row of raw.cases) {
    object(row)
    const keys = ['id','inputSha256','sourceSha256','status','unexpectedEffects']
    const { status, unexpectedEffects } = row
    const c = typeof row.id === 'string' && ids.get(row.id)
    check(c && c.policy === 'eligible' && c.inputSha256 === row.inputSha256 && c.sourceSha256 === row.sourceSha256
      && !rows.has(c.id) && typeof unexpectedEffects === 'boolean', 'case identity')
    if (status === 'observed') {
      object(row, [...keys,'cells'])
      cells(row.cells)
      rows.set(c.id, { status, unexpectedEffects, cells: row.cells as RecordOf<Cell> })
    } else {
      object(row, keys)
      check(source === 'officeview' && (status === 'unsupported' || status === 'resource'), 'refusal')
      rows.set(c.id, { status, unexpectedEffects })
    }
  }
  return rows
}

// One outcome per workflow. A known failure must survive an absent sibling.
const priority = ['exact','tolerated','missing','unsupported','resource','different','excluded'] as const
type Outcome = typeof priority[number]
function compare(c: Case, viewer?: Result, office?: Result): Outcome {
  if (c.policy !== 'eligible') return 'excluded'
  for (const result of [viewer, office]) {
    if (result?.unexpectedEffects) return 'different'
    if (result?.status !== 'observed') continue
    const actual = result.cells
    if (Object.keys(actual).length !== Object.keys(c.targets).length + Object.keys(c.controls).length ||
        Object.keys(c.controls).some(k => !isDeepStrictEqual(actual[k], c.controls[k])) ||
        Object.keys(c.targets).some(k => actual[k]?.kind !== c.targets[k].kind)) return 'different'
  }
  if (viewer && viewer.status !== 'observed') return viewer.status
  if (!viewer || office?.status !== 'observed') return 'missing'
  let outcome: Outcome = 'exact'
  for (const [key, spec] of Object.entries(c.targets)) {
    const a = viewer.cells[key], b = office.cells[key]
    if (a.display !== b.display) return 'different'
    if (Object.is(a.value, b.value)) continue
    if (spec.tolerance === 0 || Math.abs(Number(a.value) - Number(b.value)) > spec.tolerance) return 'different'
    outcome = 'tolerated'
  }
  return outcome
}
const counts = () => ({ workflows: 0, eligible: 0, heldOut: 0, exact: 0, tolerated: 0,
  different: 0, unsupported: 0, resource: 0, missing: 0, excluded: 0 })

export function scoreWorkflows(text: string, viewer?: unknown, native?: unknown) {
  const planSha256 = createHash('sha256').update(text).digest('hex')
  const plan: unknown = JSON.parse(text)
  object(plan, ['schema','viewer','office','cases'])
  check(plan.schema === 1 && Array.isArray(plan.cases) && plan.cases.length && plan.cases.length <= 10000, 'plan')
  object(plan.viewer, ['release','workerSha256','browser'])
  object(plan.office, ['build','platform','locale'])
  digest(plan.viewer.workerSha256)
  for (const name of [...Object.values(plan.viewer), ...Object.values(plan.office)])
    check(typeof name === 'string' && /^[a-z0-9][a-z0-9 ._()+-]{0,95}$/i.test(name), 'environment')
  const ids = new Map<string,Case>(), actions = new Set<string>()
  const groups = new Map<string,Case[]>()
  for (const c of plan.cases) {
    validateCase(c)
    const key = JSON.stringify([c.inputSha256, c.selection.toUpperCase(), c.action.trim().toUpperCase()])
    check(!ids.has(c.id) && !actions.has(key), 'duplicate input')
    actions.add(key); ids.set(c.id, c)
    const group = groups.get(c.workflow) ?? []
    const first = group[0]
    check(!first || (c.policy === first.policy && c.family === first.family &&
      c.track === first.track && c.heldOut === first.heldOut), 'workflow')
    group.push(c)
    groups.set(c.workflow, group)
  }
  const browser = observations(viewer, 'officeview', plan.viewer, planSha256, ids)
  const office = observations(native, 'owner-native-excel-vba', plan.office, planSha256, ids)
  const total = counts(), tracks = { button: counts(), function: counts() }
  const heldOut = { button: counts(), function: counts() }
  const families = new Map<string,ReturnType<typeof counts>>()
  const exclusions = { automatic: 0, external: 0, persistence: 0 }
  const workflows = []
  for (const group of groups.values()) {
    const c = group[0]
    const inputs = group.map(item => ({ id: item.id, outcome: compare(item, browser.get(item.id), office.get(item.id)) }))
    const outcome = priority[Math.max(...inputs.map(i => priority.indexOf(i.outcome)))]
    const family = families.get(c.family) ?? counts()
    families.set(c.family, family)
    const buckets = [total, tracks[c.track], family]
    if (c.heldOut) buckets.push(heldOut[c.track])
    for (const bucket of buckets) {
      bucket.workflows++
      bucket[outcome]++
      if (outcome !== 'excluded') {
        bucket.eligible++
        if (c.heldOut) bucket.heldOut++
      }
    }
    if (c.policy !== 'eligible') exclusions[c.policy]++
    workflows.push({ workflow: c.workflow, family: c.family, track: c.track, heldOut: c.heldOut, outcome, inputs })
  }
  const captured = { viewer: browser.size, office: office.size }
  return { planSha256, planned: { viewer: plan.viewer, office: plan.office }, captured, total, tracks, heldOut,
    families: Object.fromEntries(families), exclusions, workflows }
}
