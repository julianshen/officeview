import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { ChainOp, Wire, type Value } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import { WorkbookSnapshot, type Address } from '../src/xlsx/vba/overlay'
import { addr, makeWorkbook, names, rect, sheetMap } from './helpers/vba-lookup-plan'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

const filter = { sheet: 0, top: 0, left: 0, bottom: 3, right: 1, hidden: [2] }
const input = { B2: { value: 12 }, B3: { value: 555 }, B4: { value: -4 } }
const total = 'SUBTOTAL(109,B2:B4)'
function plan(formula: string, more: Record<string, CellInfo> = {}, others: Address[] = []) {
  const get = makeWorkbook({ 0: { ...input, D1: { formula, value: -1 }, ...more } })
  return planChain(addr('D1'), cell => {
    if (cell.row === 2) throw Error('hidden row read')
    return get(cell)
  }, () => undefined, names({ Amount: rect('B2','B4') }), undefined, sheetMap({ Data: 0, Other: 1 }), undefined,
  true, others, filter)
}

it('packs one ignored slot for a hidden value without looking at the cell', () => {
  for (const source of ['Amount', 'B2:B4', '$B$2:$B$4']) {
    const result = plan('=suBTotal( 109 , ' + source + ' )')
    expect(result.cells[0].ops).toEqual([
      { kind: 'number', value: 12 }, { kind: 'ignored' }, { kind: 'number', value: -4 },
      { kind: 'range', first: addr('B2'), last: addr('B4') }, { kind: 'subtotal', code: 109 },
    ])
  }
})

it.each([1,2,4,5,9,101,102,104,105,109])('ignores blank, Boolean and saved text with code %i', code => {
  for (const value of [null, true, '7']) {
    const [result] = plan('SUBTOTAL(' + code + ',B2:B4)', { B2: { value } }).cells
    expect(result.ops[0]).toEqual({ kind: 'ignored' })
    expect(result.ops.at(-1)).toEqual({ kind: 'subtotal', code })
  }
})
it.each([3, 103])('counts saved nonblank values without disclosing their contents for %i', code => {
  const formula = 'SUBTOTAL(' + code + ',B2:B4)'
  for (const value of [null, true, false, '7', ' ', '', '訂單', 0, -123]) {
    const result = plan(formula, { B2: { value }, B4: { value: null } })
    expect(result.cells[0].ops.slice(0, 3)).toEqual([
      value === null ? { kind: 'ignored' } : { kind: 'number', value: 1 },
      { kind: 'ignored' }, { kind: 'ignored' },
    ])
  }
  const mixed = plan(formula + '+SUBTOTAL(2,B2:B4)', { B2: { value: 'private label' } })
  expect(mixed.cells[0].ops[0]).toEqual({ kind: 'number', value: 1 })
  expect(mixed.cells[0].ops[5]).toEqual({ kind: 'ignored' })
  expect(JSON.stringify(mixed)).not.toContain('private label')
  expect(plan(formula, { B2: { value: null, formula: '0*2' } }).subtotalInputs).toEqual([addr('B2')])
  expect(() => plan(formula, { B2: { value: '7', writtenText: true } })).toThrow('summary text')
  expect(() => plan(formula, { B2: { value: 1, date: true } })).toThrow('date cell')
  expect(() => plan(formula, { B2: { value: null, error: true } })).toThrow('error input')
  expect(() => plan(formula, { B2: { value: NaN } })).toThrow('non-numeric input')
  expect(() => plan(formula, { B2: { value: 9, formula: 'SUBTOTAL(9,A2:A4)' } })).toThrow('subtotal input')
})
it.each(['0','6','110','100','1.0','+1','01','A1','2*1','"1"','-1'])('rejects code %s', code => {
  expect(() => plan('SUBTOTAL(' + code + ',B2:B4)')).toThrow('subtotal code')
})
it.each(['B1:B4','B2:B3','C2:C4','A2:C4','Other!B2:B4','B2:B4,A2:A3','B2:B4,Other!A2:A4','B2:B4,','B2:B4+1','SUM(B2:B4)'])('rejects field %s', field => {
  expect(() => plan('SUBTOTAL(9,' + field + ')')).toThrow(/MacroUnsupported/)
})
it('blocks alternative reads of hidden cells and disallows nested formula caches', () => {
  for (const suffix of ['+B3','+SUM(B2:B4)','+COUNT(B2:B4)','+Other!A1'])
    expect(() => plan(total + suffix)).toThrow('filtered input')
  expect(() => plan(total, { B2: { value: 2, formula: total } })).toThrow('formula cycle')
  expect(() => plan(total, { B2: { value: '2', writtenText: true } })).toThrow('summary text')
  expect(() => plan(total, { B2: { value: 8, date: true } })).toThrow('date cell')
  expect(() => plan(total, { B2: { value: null, error: true } })).toThrow('error input')
  expect(() => plan(total + '+Fee(1)')).toThrow(/MacroUnsupported/)
})
it('replans visible formulas once, skipping hidden errors and ignoring stale values', () => {
  const result = plan(total + '+SUBTOTAL(9,Amount)', {
    B2: { value: '#DIV/0!', error: true, formula: 'C2*2' }, C2: { value: 7, edited: true },
    B3: { value: 8, formula: '1/0' }, B4: { value: -99, formula: 'B2+1' },
  })
  expect(result.cells.map(c => c.cell)).toEqual([addr('B2'), addr('B4'), addr('D1')])
  expect(result.cells[0].ops).toEqual([{ kind: 'number', value: 7 }, { kind: 'number', value: 2 }, { kind: '*' }])
  expect(result.cells[2].ops.slice(0, 3)).toEqual([{ kind: 'ref', index: 0 }, { kind: 'ignored' }, { kind: 'ref', index: 1 }])
  expect(result.subtotalInputs).toEqual([addr('B2'), addr('B4')])
})
it.each([
  ['SUBTOTAL(9,A2:A4)', 'subtotal input'], ['E1+1', 'subtotal input'], ['B3*2', 'filtered input'],
  ['B2', 'formula cycle'], ['Other!A1', 'filtered input'], ['1+Fee(1)', 'MacroUnsupportedError'],
])('refuses unsafe calculated inputs even with numeric caches (%s)', (formula, reason) => {
  expect(() => plan(total, { B2: { value: 9, formula }, E1: { value: 4, formula: 'SUBTOTAL(9,A2:A4)' } })).toThrow(reason)
})
it('charges visible formulas to the shared cell limit', () => {
  const run = (n: number) => planChain(addr('D1'), c => c.col === 3
    ? { value: 0, formula: 'SUBTOTAL(9,B2:B' + (n + 1) + ')' }
    : { value: 0, formula: '1+2' }, () => undefined, undefined, undefined, undefined, undefined,
    true, [], { ...filter, bottom: n, hidden: [] })
  expect(run(127).cells).toHaveLength(128)
  expect(() => run(128)).toThrow('formula cells')
})
it('requires each target to depend on a filtered subtotal even with edited leaves', () => {
  const other = { E1: { formula: 'B2*2', value: 5 }, B2: { value: 7, edited: true } }
  expect(() => plan('B2', other)).toThrow('no filtered subtotal')
  expect(() => plan(total, other, [addr('E1')])).toThrow('no filtered subtotal')
  expect(plan(total, { E1: { formula: 'D1*2', value: -1 } }, [addr('E1')]).outputs).toEqual([0,1])
})
it('limits work before packing data and bounds worksheet calls', () => {
  const call = (n: number) => Array(n).fill(total).join('+')
  expect(plan(call(32)).cells).toHaveLength(1)
  expect(() => plan(call(33))).toThrow('MacroLimitError')
  const wide = (bottom: number) => planChain(addr('D1'), cell => cell.col === 3 ?
    { value: 0, formula: 'SUBTOTAL(9,B2:B' + (bottom + 1) + ')' } : undefined,
  () => undefined, undefined, undefined, undefined, undefined, true, [], { ...filter, bottom })
  expect(wide(1024).cells[0].ops).toHaveLength(1026)
  expect(() => wide(1025)).toThrow('range cells')
})

const book = buildVbaCase({
  ...VBA_CASES.find(c => c.id === 'B16-ordinary')!,
  input: { A1: 'Amount', B1: 'Posted', A2: 5, B2: 12, A3: 8, B3: 555, A4: 5, B4: -4,
    D1: -1, E1: -2, F1: -3, G1: -4 },
  formulas: { D1: 'SUBTOTAL(109,Orders[Posted])', E1: 'D1*2', F1: 'SUBTOTAL(1,B2:B4)', G1: 'B2*10' },
})
function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(4096))
  fill(w)
  w.finish()
  return new Wire(w.bytes,true)
}
async function setup(edit = false, hidden = [2]) {
  const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await book)))
  const { overlay } = snapshot.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(Number(edit))
    if (edit) { w.write(0); w.write(1); w.write(1); w.scalar(14) }
    for (const v of [1,0,0,0,3,1,hidden.length,...hidden]) w.write(v)
  }),new Map())
  return { snapshot, overlay }
}
const vector = (...values: Value[]) => wire(w => { w.write(values.length); values.forEach(v => w.scalar(v)) })
it('reviews a filter-only table without an edit, sends no hidden value and preserves the filter', async () => {
  const { snapshot, overlay } = await setup()
  expect(overlay.size).toBe(0)
  const review = snapshot.reviewDependent(addr('E1'),overlay)
  expect(review.filtered).toEqual({ sheet: 0, operations: ['SUM'], visible: 2, total: 3 })
  expect(review.addresses).toEqual(['D1','E1'])
  expect(review.tableInputs).toEqual(['Orders[Posted] (B2:B4)'])
  const w = wire(review.encode)
  expect([w.uint(),w.uint(),w.uint(),w.value(),w.uint(),w.uint(),w.value()]).toEqual([
    2,5,ChainOp.Number,12,ChainOp.Ignored,ChainOp.Number,-4])
  expect([w.uint(),w.uint(),w.uint(),w.uint(),w.uint()]).toEqual([ChainOp.Range,3,1,ChainOp.Subtotal,109])
  const next = review.accept(vector(8,16)).overlay
  expect(snapshot.filter(next)?.hidden).toEqual([2])
  expect(() => snapshot.reviewChain(addr('E1'),next,[])).toThrow('MacroProtectionError')
  expect(() => snapshot.encode(w,next,0)).toThrow('MacroProtectionError')
  expect(snapshot.clearFilter(next).size).toBe(0)
  expect(() => snapshot.reviewDependent(addr('E1'),snapshot.clearFilter(next))).toThrow('subtotal filter')
})
it('rolls back malformed replies and restores the procedure edit after clearing multiple calculations', async () => {
  const { snapshot, overlay } = await setup(true)
  const first = snapshot.reviewDependent(addr('E1'),overlay).accept(vector(10,20)).overlay
  const batch = snapshot.reviewBatch(0,'E1:F1',first)
  for (const bad of [vector(10), vector(10,20,null), vector(10,20,'oops'), vector(10,20,5,7)])
    expect(() => batch.accept(bad)).toThrow()
  expect(snapshot.filter(first)?.hidden).toEqual([2])
  expect(first.size).toBe(3)
  expect(() => snapshot.reviewDependent(addr('G1'),first)).toThrow('no filtered subtotal')
  const next = batch.accept(vector(10,20,5)).overlay
  expect(snapshot.filter(next)?.hidden).toEqual([2])
  expect(snapshot.clearFilter(next)).toEqual(overlay)
  expect(snapshot.filter(snapshot.clearFilter(next))).toBeUndefined()
})
it('records zero matches and rejects targets on hidden rows', async () => {
  const { snapshot, overlay } = await setup(false, [1,2,3])
  expect(snapshot.reviewDependent(addr('D1'),overlay).filtered?.visible).toBe(0)
  expect(() => snapshot.reviewDependent(addr('D3'),overlay)).toThrow('MacroProtectionError')
})

it('packs adjacent columns in row order and retains each occurrence of overlapping fields', () => {
  const { cells } = plan('SUBTOTAL(109,A2:B4,Amount,B2:B4)', { A2: { value: 5 }, A4: { value: 6 } })
  const one = [
    { kind: 'number', value: 12 }, { kind: 'ignored' }, { kind: 'number', value: -4 },
    { kind: 'range', first: addr('B2'), last: addr('B4') },
  ]
  expect(cells[0].ops).toEqual([
    { kind: 'number', value: 5 }, { kind: 'number', value: 12 },
    { kind: 'ignored' }, { kind: 'ignored' },
    { kind: 'number', value: 6 }, { kind: 'number', value: -4 },
    { kind: 'range', first: addr('A2'), last: addr('B4') },
    ...one, ...one, { kind: 'subtotal', code: 109, argc: 3 },
  ])
})
it('recomputes an overlapping product once but passes it to every requested field', () => {
  const result = plan('SUBTOTAL(9,A2:B4,B2:B4)', { B4: { formula: '2*3', value: 999 } })
  expect(result.subtotalInputs).toEqual([addr('B4')])
  expect(result.cells[1].ops.filter(op => op.kind === 'ref')).toEqual([{kind:'ref',index:0},{kind:'ref',index:0}])
})
it('applies date, stale input and nested subtotal checks through the last column and field', () => {
  for (const fields of ['A2:B4','A2:A4,B2:B4']) {
    for (const [cell, reason] of [
      [{ value: 123, date: true }, 'date cell'], [{ value: '9', writtenText: true }, 'summary text'],
      [{ value: 9, formula: 'SUBTOTAL(9,A2:A4)' }, 'subtotal input'],
    ] as const) expect(() => plan('SUBTOTAL(9,' + fields + ')', { B4: cell })).toThrow(reason)
  }
})
it('bounds the number of fields, including duplicate ranges', () => {
  const repeat = (n: number) => plan('SUBTOTAL(9,' + Array(n).fill('Amount').join(',') + ')')
  expect(repeat(29).cells[0].ops.at(-1)).toEqual({kind:'subtotal',code:9,argc:29})
  expect(() => repeat(30)).toThrow('subtotal arguments')
})

it('charges a wide input by area and charges overlapping ranges again', () => {
  const build = (bottom: number, repeat = false) => {
    const rect = 'A2:B' + (bottom + 1)
    return planChain(addr('D1'), cell => cell.col === 3 ?
      { value: 0, formula: 'SUBTOTAL(9,' + rect + (repeat ? ',' + rect : '') + ')' } : undefined,
    () => undefined, undefined, undefined, undefined, undefined, true, [], { ...filter, bottom })
  }
  expect(build(512).cells[0].ops).toHaveLength(1026)
  expect(() => build(513)).toThrow('range cells')
  expect(build(511, true).cells[0].ops).toHaveLength(2047)
  expect(() => build(512, true)).toThrow('total ops')
})

it('shares visible column references across repeated and overlapping batch subtotal inputs', () => {
  const column = { col: 1, formula: '[@Amount]*2', parts: [0, '*', '2'] }
  const more = {
    A2: { value: 1 }, A4: { value: 3 },
    B2: { value: -1, formula: 'A2*2', column },
    B4: { value: -1, formula: 'A4*2', column },
    E1: { value: -1, formula: 'SUBTOTAL(103,B2:B4,B2:B4)' },
    F1: { value: -1, formula: 'SUBTOTAL(109,B2:B4,A2:A4)' },
  }
  const { cells, subtotalInputs } = plan(total, more, [addr('E1'),addr('F1')])
  const pair = [{kind:'ref',index:0},{kind:'ref',index:1}]
  const compact = [...pair, {kind:'range',...rect('B2','B4'),visibleRows:2}]
  expect(cells[2].ops).toEqual([...compact,{kind:'subtotal',code:109}])
  expect(cells[3].ops).toEqual([...compact,...compact,{kind:'subtotal',code:103,argc:2}])
  expect(subtotalInputs).toEqual([addr('B2'),addr('B4')])
  // A mixed subtotal still packs both ranges at their full common height.
  expect(cells[4].ops).toEqual([
    pair[0],{kind:'ignored'},pair[1],{kind:'range',...rect('B2','B4')},
    {kind:'number',value:1},{kind:'ignored'},{kind:'number',value:3},
    {kind:'range',...rect('A2','A4')},{kind:'subtotal',code:109,argc:2},
  ])
})

it('preserves row order and full addresses for a rectangle of shared calculated fields', () => {
  const a = { col: 0, formula: '[@Units]*2', parts: [2,'*','2'] }
  const b = { col: 1, formula: '[@Units]*3', parts: [2,'*','3'] }
  const { cells } = plan('SUBTOTAL(109,A2:A4)', {
    A2: { value: -1, formula: 'C2*2', column: a }, A4: { value: -1, formula: 'C4*2', column: a },
    B2: { value: -1, formula: 'C2*3', column: b }, B4: { value: -1, formula: 'C4*3', column: b },
    C2: { value: 2 }, C4: { value: 4 }, E1: { value: -1, formula: 'SUBTOTAL(109,A2:B4)' },
  }, [addr('E1')])
  // Both A cells precede the first output. The two B cells follow it.
  expect(cells[5].ops).toEqual([
    ...[0,3,1,4].map(index => ({ kind:'ref', index })),
    {kind:'range', ...rect('A2','B4'), visibleRows:2}, {kind:'subtotal', code:109, argc:1},
  ])
})

it('keeps empty-filter subtotals full height without reading or packing a hidden value', () => {
  const hidden = { ...filter, hidden: [1,2,3] }
  const { cells } = planChain(addr('D1'), cell => {
    if (cell.row !== 0) throw Error('hidden row was read')
    return { formula: total, value: -1 }
  }, () => undefined, undefined, undefined, undefined, undefined, true, [addr('E1')], hidden)
  for (const cell of cells) expect(cell.ops).toEqual([
    {kind:'ignored'}, {kind:'ignored'}, {kind:'ignored'},
    {kind:'range', ...rect('B2','B4')}, {kind:'subtotal', code:109},
  ])
})

it('bounds large subtotal inputs before reading data and requires a fully calculated batch', () => {
  const run = (bottom: number, hidden: number[], inputs: string, batch: boolean, read?: (c: Address) => CellInfo) =>
    planChain(addr('D1'), cell => {
      if (cell.row === 0) return { formula: 'SUBTOTAL(109,' + inputs + ')', value: -1 }
      if (!read || hidden.includes(cell.row)) throw Error('unexpected data read')
      return read(cell)
    }, () => undefined, undefined, undefined, undefined, undefined, true, batch ? [addr('E1')] : [],
    { ...filter, bottom, right: 15, hidden })
  const sparse = Array.from({length:999}, (_, i) => i + 1)
  expect(() => run(1000, sparse, 'A2:B1001', false)).toThrow('range cells')
  expect(() => run(1000, [...sparse,1000], 'A2:B1001', true)).toThrow('range cells')
  expect(() => run(1000, sparse, 'A2:I1001', true)).toThrow('range cells')
  expect(() => run(1001, sparse, 'A2:B1002', true)).toThrow('range cells')
  expect(() => run(1000, sparse.slice(0, 795), 'A2:E1001', true)).toThrow('range cells') // 1,025 visible
  expect(() => run(1000, sparse, 'A2:B1001', true, () => ({value: 1}))).toThrow('range cells')
  const column = (col: number) => ({col, formula:'[@Units]*2', parts:[2,'*','2']})
  const read = (c: Address) => c.col === 2 ? {value: 1}
    : {value: -1, formula:'C1001*2', column:column(c.col)}
  expect(() => run(1000, sparse, 'A2:B1001,C2:C1001', true, read)).toThrow('range cells')
  const { cells } = run(1000, sparse, 'A2:B1001', true, read)
  expect(cells[2].ops).toEqual([{kind:'ref',index:0}, {kind:'ref',index:1},
    {kind:'range', ...rect('A2','B1001'), visibleRows:1}, {kind:'subtotal', code:109, argc:1}])
})

it('only extends the operation budget for verified table inputs to batch subtotals', () => {
  const column = { col: 1, formula: '[@Amount]*2', parts: [0, '*', '2'] }
  const build = (repeats: number, calculated: boolean) =>
    planChain(addr('D1'), cell => {
      if (!cell.row) return { value: -1, formula: 'SUBTOTAL(109,' + Array(repeats).fill('B2:B501').join(',') + ')' }
      if (cell.col === 1 && calculated) return { value: -1, formula: 'A' + (cell.row + 1) + '*2', column }
      return { value: 1 }
    }, () => undefined, undefined, undefined, undefined, undefined, true, [addr('E1')],
    { ...filter, bottom: 500, hidden: [] })

  // Two outputs read 8,000 values, calculated from just 500 rows.
  expect(build(8, true).cells).toHaveLength(502)
  expect(() => build(9, true)).toThrow('total ops')
  expect(() => build(4, false)).toThrow('total ops')
})
