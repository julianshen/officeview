// Raw transport cases complement the end-to-end invoice workbook.
export async function tableBatchChecks(check) {
  const num = x => [0, x], ref = i => [1, i]
  const batch = (rows, templates, expected, outputs = [rows.length, rows.length + 1]) => {
    const subtotal = [...rows.map((_, i) => ref(i)), [8, rows.length, 1], [21, 109]]
    return check('', expected, { templates, batch: outputs, chain: [...rows, subtotal, [ref(rows.length)]] })
  }
  const unsupported = 'MacroUnsupportedError (table ', limit = 'MacroLimitError (table '
  const product = x => [num(x), num(2), [5]]
  const rounded = i => [ref(i), num(1), [16, 0]]
  await batch([product(1.25), rounded(0), product(-2), rounded(2)], [0,1,0,1], [2.5,2.5,-4,-4,-3,-3])
  await batch([product(1),product(2)], [0,0], unsupported + 'output', [0,2])
  await batch([product(1)], [1], unsupported + 'template')
  await batch([product(1),product(2)], [null,0], unsupported + 'template')
  await batch([product(1),product(2),product(3)], [0,0,1], unsupported + 'template')
  await batch([product(1), rounded(0)], [null,1], unsupported + 'reference')
  await batch([product(1), rounded(1)], [0,1], 'MacroUnsupportedError (chain reference')
  await batch([product(1), rounded(0), rounded(2)], [0,1,1], 'MacroUnsupportedError (chain reference')
  await batch([product(1), product('text')], [0,0], 'MacroUnsupportedError (chain input')
  await batch([[num(1),num(0),[16,1]]], [0], unsupported + 'rounding')
  for (const op of [[2,'Foo',0], [8,1,1], [11,'abc'], [18], [21,9], [22,9,1]]) {
    await batch([[op]], [0], unsupported + 'operator')
  }
  // Preflight even the last row before dividing in the first.
  const divide = x => [num(10),num(x),[6]]
  await batch([divide(0), [[18]]], [0,1], unsupported + 'operator')
  await batch([divide(1), divide(0)], [0,0], 'MacroRuntimeError (division by zero')
  const many = (n, ops, expected) => batch(Array(n).fill(ops), Array(n).fill(0), expected)
  await many(750, product(2), [...Array(750).fill(4),3000,3000])
  await many(751, product(2), limit + 'cells')
  const round = [num(2.5),num(0),[16,0]]
  await many(500, round, [...Array(500).fill(3),1500,1500])
  await many(501, round, limit + 'rounds')
  const signs = n => [num(1), ...Array(n - 1).fill([7])]
  await many(128, signs(32), [...Array(128).fill(-1),-128,-128])
  await many(129, signs(32), limit + 'operations')
  await check('', unsupported + 'subtotal', { templates: [0], batch: [1,2], chain: [product(2),[ref(0)],[ref(1)]] })
  await check('', 'MacroLimitError (chain cells', { dependent:true, templates:[0], chain:[product(1)] })
}
