import { createRoot } from 'react-dom/client'
import { useState } from 'react'
import { OfficeFile } from '../../src/components/OfficeFile'
import { businessWorkbook } from './vba-workbook'

import { buildVbaCase, VBA_CASES } from './vba-cases'
import hashes from './vba-case-hashes.json'

const ordinary = ['normal', 'signed', 'locked', 'automatic', 'rollback'] as const
const cases = [...ordinary, ...VBA_CASES.map(item => item.id)]
void Promise.all([...ordinary.map(businessWorkbook), ...VBA_CASES.map(buildVbaCase)]).then(async files => {
  for (const [i, item] of VBA_CASES.entries()) {
    const digest = await crypto.subtle.digest('SHA-256', files[ordinary.length + i].slice())
    const hex = Array.from(new Uint8Array(digest), b => b.toString(16).padStart(2, '0')).join('')
    if (hex !== hashes[item.id as keyof typeof hashes]) throw new Error('Workbook changed ' + item.id)
  }
  // B11/F11 have the same displayed dates in both systems. Their raw
  // serials are pinned separately, including the General cell in B11.
  document.body.dataset.workflows = JSON.stringify(VBA_CASES.map(({ id, entry, target, input, expected, lines, dateCells }) => ({
    id, entry, target, lines,
    input: dateCells ? { ...input, A2: '2/29/2024', B2: '2/28/2024' } : input,
    expected: dateCells ? { ...expected, A2: '2/29/2024', B2: '3/1/2024' } : expected,
  })))
  const originals = files.map(bytes => bytes.slice())
  function Demo() {
    const [index, choose] = useState(0)
    const [copy, allow] = useState(true)
    const [notice, show] = useState(true)
    const [enabled, set] = useState(false)
    return <>
      <label>Workbook <select value={index} onChange={e => choose(Number(e.target.value))}>
        {cases.map((name,i) => <option key={name} value={i}>{name}</option>)}
      </select></label>
      <button onClick={() => allow(!copy)}>Toggle copy</button>
      <button onClick={() => show(!notice)}>Toggle notice</button>
      <button onClick={() => set(!enabled)}>{enabled ? 'Revoke' : 'Enable'}</button>
      <button onClick={() => {
        document.body.dataset.unchanged = String(originals.every((bytes, index) =>
          bytes.length === files[index].length && bytes.every((byte, i) => files[index][i] === byte)))
      }}>Compare bytes</button>
      <div style={{ height: 740, display: 'flex', flexDirection: 'column' }}>
        <OfficeFile title={cases[index] + ".xlsm"} data={files[index]} allowCopy={copy} macroNotice={notice} interactiveSheets allowMacroExecution={enabled}/>
      </div>
    </>
  }
  createRoot(document.getElementById('demo')!).render(<Demo/>)
})
