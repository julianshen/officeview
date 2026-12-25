import { createRoot } from 'react-dom/client'
import { useState } from 'react'
import { OfficeFile } from '../../src/components/OfficeFile'
import { businessWorkbook } from './vba-workbook'

const cases = ['normal', 'signed', 'locked', 'automatic'] as const
void Promise.all(cases.map(businessWorkbook)).then(files => {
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
