/**
 * The `?controller` panel's Tools mode: runs @officeview/assistant's tools against the demo viewer, the way a host
 * hands them to a model. Numbers here are 1-based, as the tools take them.
 */
import { useEffect, useRef, useState, type RefObject } from 'react'
import type { OfficeViewerHandle } from '../components/present'
import { isStreamSource } from '../stream/source'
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

type PendingShow = { from?: number; resolve: (outcome: 'started' | 'dismissed') => void; reject: (failure: unknown) => void }

/** `document` changes identity when the demo opens another document; a pending slideshow request is then dismissed. */
export function ToolsPanel({ viewer, document }: { viewer: RefObject<OfficeViewerHandle | null>; document: unknown }) {
  const [pending, setPending] = useState<PendingShow | null>(null)
  const pendingRef = useRef<PendingShow | null>(null)
  const ask = (next: PendingShow | null) => {
    pendingRef.current = next
    setPending(next)
  }
  const streamed = useRef(false)
  streamed.current = isStreamSource(document)
  /** `from` in present()'s numbering: a streamed deck counts shown slides only, so hidden pages below it are subtracted. */
  const presentIndex = async (from: number | undefined): Promise<number | undefined> => {
    if (from === undefined || !streamed.current) return from
    const controller = await viewer.current?.controller()
    const outline = controller ? await controller.outline() : undefined
    const hidden = outline && !('error' in outline) ? outline.hidden ?? [] : []
    if (hidden.includes(from)) throw Object.assign(new Error(`slide ${from + 1} is hidden, so the show cannot start on it`), { code: 'invalid-slide' })
    return from - hidden.filter((page) => page < from).length
  }
  const [tools] = useState(() => createDocumentTools(viewer, {
    requestSlideshow: async ({ from, signal }) => {
      const at = await presentIndex(from)
      if (signal.aborted) return 'dismissed'
      return new Promise((resolve, reject) => {
        const request: PendingShow = { from: at, resolve, reject }
        ask(request)
        signal.addEventListener('abort', () => {
          if (pendingRef.current === request) ask(null)
        }, { once: true })
      })
    },
  }))
  const [name, setName] = useState(tools.definitions[0].name)
  const [input, setInput] = useState(EXAMPLES[tools.definitions[0].name])
  const [result, setResult] = useState('')
  const [presentError, setPresentError] = useState('')

  useEffect(() => () => tools.dispose(), [tools])

  useEffect(() => () => {
    const open = pendingRef.current
    if (!open) return
    open.resolve('dismissed')
    ask(null)
  }, [document])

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
    setPresentError('')
    ask(null)
    const view = viewer.current
    if (outcome === 'dismissed' || !view) {
      pending.resolve('dismissed')
      return
    }
    view.present({ from: pending.from }).then(
      () => pending.resolve('started'),
      (e: unknown) => {
        setPresentError(`present() failed: ${e instanceof Error ? e.message : String(e)}`)
        pending.reject(e)
      },
    )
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
      {presentError && <div data-testid="tool-present-error" role="alert">{presentError}</div>}
      <pre data-testid="tool-result" style={{ margin: 0, whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>{result}</pre>
    </div>
  )
}
