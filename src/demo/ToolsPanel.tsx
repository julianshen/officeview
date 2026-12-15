/**
 * The `?controller` panel's Tools mode: runs @officeview/assistant's tools against the demo viewer, the way a host
 * hands them to a model. Numbers here are 1-based, as the tools take them.
 */
import { useState, type RefObject } from 'react'
import type { OfficeViewerHandle } from '../components/present'
import { createDocumentTools } from '../../packages/assistant/src/index'

const EXAMPLES: Record<string, string> = {
  get_outline: '{}',
  get_text: '{ "page": 1 }',
  get_cells: '{ "sheet_number": 1, "range": "A1:C5" }',
  search: '{ "query": "the" }',
  show_match: '{ "match": 1 }',
  go_to: '{ "page": 2 }',
  slideshow: '{ "action": "start" }',
}

type PendingShow = { from?: number; resolve: (outcome: 'started' | 'dismissed') => void }

export function ToolsPanel({ viewer }: { viewer: RefObject<OfficeViewerHandle | null> }) {
  const [pending, setPending] = useState<PendingShow | null>(null)
  const [tools] = useState(() => createDocumentTools(viewer, {
    requestSlideshow: ({ from }) => new Promise((resolve) => setPending({ from, resolve })),
  }))
  const [name, setName] = useState(tools.definitions[0].name)
  const [input, setInput] = useState(EXAMPLES[tools.definitions[0].name])
  const [result, setResult] = useState('')

  const choose = (next: string) => {
    setName(next)
    setInput(EXAMPLES[next] ?? '{}')
  }
  const runTool = async () => {
    let parsed: unknown
    try {
      parsed = JSON.parse(input)
    } catch (e) {
      setResult(`input is not JSON: ${e instanceof Error ? e.message : String(e)}`)
      return
    }
    setResult('running…')
    setResult(JSON.stringify(await tools.run(name, parsed), null, 1))
  }
  const settle = (outcome: 'started' | 'dismissed') => {
    if (!pending) return
    if (outcome === 'started') viewer.current?.present({ from: pending.from }).catch((e: unknown) => setResult(`present() failed: ${e instanceof Error ? e.message : String(e)}`))
    pending.resolve(outcome)
    setPending(null)
  }

  const box = { display: 'flex', gap: 4, alignItems: 'center', flexWrap: 'wrap' as const }
  return (
    <div data-testid="tools-panel" style={{ display: 'flex', flexDirection: 'column', gap: 4, borderTop: '1px solid #3a4150', paddingTop: 4 }}>
      <div style={box}>
        <select data-testid="tool-name" aria-label="tool" value={name} onChange={(e) => choose(e.target.value)} style={{ font: 'inherit' }}>
          {tools.definitions.map((d) => <option key={d.name} value={d.name}>{d.name}</option>)}
        </select>
        <button data-testid="tool-run" onClick={() => void runTool()}>Run</button>
      </div>
      <textarea data-testid="tool-input" aria-label="tool input" value={input} onChange={(e) => setInput(e.target.value)} rows={3} style={{ font: 'inherit', width: '100%', boxSizing: 'border-box' }} />
      {pending && (
        <div style={box}>
          <button data-testid="tool-start-show" onClick={() => settle('started')}>Start slideshow</button>
          <button data-testid="tool-dismiss-show" onClick={() => settle('dismissed')}>Dismiss</button>
        </div>
      )}
      <pre data-testid="tool-result" style={{ margin: 0, whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>{result}</pre>
    </div>
  )
}
