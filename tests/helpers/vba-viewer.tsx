import { createRoot } from 'react-dom/client'
import { useState } from 'react'
import { OfficeFile } from '../../src/components/OfficeFile'
import { businessWorkbook } from './vba-workbook'

void businessWorkbook().then(data => {
  const original = data.slice()
  function Demo() {
    const [enabled, set] = useState(false)
    return <>
      <button onClick={() => set(!enabled)}>{enabled ? 'Revoke' : 'Enable'}</button>
      <button onClick={() => {
        document.body.dataset.unchanged = String(original.every((byte, i) => data[i] === byte) && data.length === original.length)
      }}>Compare bytes</button>
      <div style={{ height: 740, display: 'flex', flexDirection: 'column' }}>
        <OfficeFile title="Orders.xlsm" data={data} interactiveSheets allowMacroExecution={enabled}/>
      </div>
    </>
  }
  createRoot(document.getElementById('demo')!).render(<Demo/>)
})
