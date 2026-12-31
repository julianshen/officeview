import { createHash } from 'node:crypto'
import { expect, it } from 'vitest'
import { scoreWorkflows } from '../scripts/vba-workflows'

// Artificial comparison records only. No Excel or interpreter.
const sha = (s: string) => createHash('sha256').update(s).digest('hex')
const number = (value: number, display = String(value)) => ({ kind: 'number', value, display })
function fixture() {
  const entry = (id: string, workflow: string, track = 'button', policy = 'eligible') => ({
    id, workflow, track, policy, family: 'invoices', heldOut: track === 'function',
    inputSha256: sha(id), sourceSha256: sha(workflow), dateSystem: '1900',
    selection: 'Data!A1', action: 'Private action label', targets: { 'Data!B1': { kind: 'number', tolerance: 0.001 } },
    controls: { 'Data!A1': number(1) },
  })
  const plan = {
    schema: 1, viewer: { release: 'test', workerSha256: sha('test'), browser: 'Mock' },
    office: { build: 'Mock', platform: 'Test', locale: 'en-US' },
    cases: [entry('a', 'issue'), entry('b', 'issue'), entry('c', 'fee', 'function'),
      entry('d', 'export', 'button', 'persistence')],
  }
  const results = plan.cases.slice(0, 3).map(({ id, inputSha256, sourceSha256 }) => ({
    id, inputSha256, sourceSha256, status: 'observed', unexpectedEffects: false,
    cells: { 'Data!B1': number(2), 'Data!A1': number(1) },
  }))
  const planSha256 = sha(JSON.stringify(plan))
  const viewer = { source: 'officeview', planSha256, environment: plan.viewer, cases: results }
  const native = { source: 'owner-native-excel-vba', planSha256, environment: plan.office, cases: structuredClone(results) }
  return { plan, viewer, native }
}
it('counts workflows once, keeps both tracks separate and reports exclusions against the full set', () => {
  const { plan, viewer, native } = fixture()
  const r = scoreWorkflows(JSON.stringify(plan), viewer, native)
  expect(r.total).toMatchObject({ workflows: 3, eligible: 2, exact: 2, excluded: 1 })
  expect(r.tracks.button).toMatchObject({ workflows: 2, eligible: 1, exact: 1 })
  expect(r.tracks.function).toMatchObject({ workflows: 1, heldOut: 1, exact: 1 })
  expect(r.families.invoices.exact).toBe(2)
  expect(r.exclusions.persistence).toBe(1)
  expect(JSON.stringify(r)).not.toMatch(/Private action|Data!|unexpectedEffects/)
})
it('keeps missing captures in the denominator, even when both recordings omit a case', () => {
  const { plan, viewer, native } = fixture()
  const text = JSON.stringify(plan)
  expect(scoreWorkflows(text).total.missing).toBe(2)
  expect(scoreWorkflows(text, viewer).total.missing).toBe(2)
  native.cases.pop()
  viewer.cases.pop()
  expect(scoreWorkflows(text, viewer, native).total).toMatchObject({ eligible: 2, exact: 1, missing: 1 })
})
it('permits only predeclared absolute error on numeric targets with identical displays', () => {
  const { plan, viewer, native } = fixture()
  const compare = () => scoreWorkflows(JSON.stringify(plan), viewer, native).total
  viewer.cases[1].cells['Data!B1'] = number(2.0005, '2')
  expect(compare().tolerated).toBe(1)
  viewer.cases[1].cells['Data!B1'] = number(2.0005)
  expect(compare().different).toBe(1)
  viewer.cases[1].cells['Data!B1'] = number(2.01, '2')
  expect(compare().different).toBe(1)
  Object.assign(viewer.cases[1].cells['Data!B1'], { kind: 'text', value: '2', display: '2' })
  expect(compare().different).toBe(1)
})
it('treats changed controls, extra cells or unexpected effects as failures even without a reference', () => {
  const { plan, viewer } = fixture()
  const compare = () => scoreWorkflows(JSON.stringify(plan), viewer).total
  viewer.cases[0].unexpectedEffects = true
  expect(compare().different).toBe(1)
  viewer.cases[0].unexpectedEffects = false
  viewer.cases[0].cells['Data!A1'] = number(1.00001, '1')
  expect(compare().different).toBe(1)
  viewer.cases[0].cells['Data!A1'] = number(1)
  Object.assign(viewer.cases[0].cells, { 'Data!C1': number(1) })
  expect(compare().different).toBe(1)
})
it('records policy, unsupported and resource outcomes separately', () => {
  const { plan, viewer } = fixture()
  const cases = viewer.cases.map(({id, inputSha256, sourceSha256}, i) =>
    ({id, inputSha256, sourceSha256, status: i === 2 ? 'resource' : 'unsupported', unexpectedEffects: false}))
  expect(scoreWorkflows(JSON.stringify(plan), { ...viewer, cases }).total)
    .toMatchObject({ eligible: 2, unsupported: 1, resource: 1, excluded: 1 })
})
it('binds both observations to the exact preregistration and capture environment', () => {
  const { plan, viewer, native } = fixture()
  const text = JSON.stringify(plan)
  expect(() => scoreWorkflows(text + ' ', viewer, native)).toThrow()
  for (const change of [{source: 'worksheet'}, {environment: {...native.environment, build:'other'}},
    {cases: [...native.cases, native.cases[0]]}, {cases: [{...native.cases[0], sourceSha256:sha('rewrite')}]},
    {cases: [{...native.cases[0], inputSha256:sha('other')}]}, {cases: [{...native.cases[0], id:'d'}]}])
    expect(() => scoreWorkflows(text, viewer, {...native, ...change})).toThrow()
  expect(() => scoreWorkflows(text, native, viewer)).toThrow()
})
it('rejects duplicate actions, inconsistent workflows and invalid tolerances before any captures', () => {
  const { plan } = fixture()
  for (const change of [{ id: 'a' }, {inputSha256: plan.cases[0].inputSha256}, {track: 'function'},
    { heldOut: true }, {family:'other'}, {policy:'external'}, {controls:{}}, {selection:'Data!XFE1'},
    {targets:{'Data!B1':{kind:'currency',tolerance:1}}}, {targets:{'Data!A1':{kind:'number',tolerance:0}}},
    {targets:{'Data!B1':{kind:'number',tolerance:-0.01}}}]) {
    const bad = structuredClone(plan)
    Object.assign(bad.cases[1], change)
    expect(() => scoreWorkflows(JSON.stringify(bad))).toThrow()
  }
})

it('compares exact Currency strings beyond the safe integer boundary and treats blanks as explicit values', () => {
  const { plan, viewer, native } = fixture()
  Object.assign(plan.cases[0].targets, {
    'Data!B1': { kind: 'currency', tolerance: 0 }, 'Data!C1': { kind: 'blank', tolerance: 0 },
  })
  const text = JSON.stringify(plan)
  for (const file of [viewer, native]) {
    file.planSha256 = sha(text)
    Object.assign(file.cases[0].cells, {
      'Data!B1': {kind:'currency', value:'562949953421312.0001', display:'562949953421312'},
      'Data!C1': {kind:'blank', value:null, display:''},
    })
  }
  expect(scoreWorkflows(text, viewer, native).total.exact).toBe(2)
  Object.assign(native.cases[0].cells['Data!B1'], { value:'562949953421312.0002' })
  expect(scoreWorkflows(text, viewer, native).total.different).toBe(1)
  Object.assign(native.cases[0].cells['Data!B1'], { value:562949953421312 })
  expect(() => scoreWorkflows(text, viewer, native)).toThrow('typed value')
})

it('keeps a failed input visible above tolerated or missing siblings', () => {
  const { plan, viewer, native } = fixture()
  viewer.cases[0].cells['Data!B1'] = number(3)
  for (const cases of [native.cases, [native.cases[0]]]) {
    const result = scoreWorkflows(JSON.stringify(plan), viewer, {...native, cases})
    expect(result.tracks.button.different).toBe(1)
    expect(result.captured.office).toBe(cases.length)
  }
})

it('never credits a refused action with side effects or accepts a refusal in place of native evidence', () => {
  const { plan, viewer, native } = fixture()
  const { id, inputSha256, sourceSha256 } = viewer.cases[0]
  const cases = [{id, inputSha256, sourceSha256, status: 'unsupported', unexpectedEffects: true}]
  const text = JSON.stringify(plan)
  expect(scoreWorkflows(text, {...viewer, cases}).total.different).toBe(1)
  expect(() => scoreWorkflows(text, viewer, {...native, cases})).toThrow('refusal')
})

it('reports each held-out track separately and does not inflate its denominator with policy exclusions', () => {
  const { plan } = fixture()
  plan.cases[3].heldOut = true
  const result = scoreWorkflows(JSON.stringify(plan))
  expect(result.heldOut.button).toMatchObject({ workflows: 1, eligible: 0, excluded: 1 })
  expect(result.heldOut.function).toMatchObject({ workflows: 1, eligible: 1, missing: 1 })
  expect(result.captured).toEqual({ viewer: 0, office: 0 })
})

it('handles dates, errors, booleans, text and cleared cells without coercion', () => {
  const { plan, viewer, native } = fixture()
  for (const [kind,value,display] of [
    ['date', 43889, '2/29/24'], ['error', '#N/A', '#N/A'], ['boolean', true, 'TRUE'],
    ['text', '007', '007'], ['blank', null, ''],
  ]) {
    Object.assign(plan.cases[0].targets['Data!B1'], {kind, tolerance:0})
    const text = JSON.stringify(plan)
    for (const file of [viewer,native]) {
      file.planSha256 = sha(text)
      Object.assign(file.cases[0].cells['Data!B1'], {kind, value, display})
    }
    expect(scoreWorkflows(text, viewer, native).total.exact).toBe(2)
    Object.assign(native.cases[0].cells['Data!B1'], {kind:'number',value:0})
    expect(scoreWorkflows(text, viewer, native).total.different).toBe(1)
  }
})
