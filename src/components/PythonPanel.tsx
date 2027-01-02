import { useContext, useEffect, useId, useState, type ReactElement, type SyntheticEvent } from 'react'
import { python as messages } from '../i18n/en/python'
import { TextContext, useText } from '../i18n/react'
import type { PythonCell, PythonInfo, PythonResult } from '../xlsx/python'
import type { RichArray, RichImage } from '../xlsx/richValues'

const CODE = { maxHeight: '32vh', overflow: 'auto', fontFamily: 'monospace', whiteSpace: 'pre' } as const
/** At most this many preview rows and columns are shown for one saved card. */
const PREVIEW_ROWS = 20, PREVIEW_COLS = 12
/** At most this many cells are listed, and this many characters of one piece of code shown: many cells may share one very long script. */
export const PANEL_CELLS = 200, PANEL_CODE_CHARS = 20_000

function Code({ text }: { text: string }): ReactElement {
  // Code is not in the viewer's language: no language tag, left to right.
  return <pre tabIndex={0} lang="" dir="ltr" style={CODE}>{text.length > PANEL_CODE_CHARS ? `${text.slice(0, PANEL_CODE_CHARS)}\n…` : text}</pre>
}

function Preview({ table, label }: { table: RichArray; label: string }): ReactElement {
  const rows = Math.min(table.rows, PREVIEW_ROWS), cols = Math.min(table.cols, PREVIEW_COLS)
  const at = (r: number, c: number) => { const v = table.values[r * table.cols + c]; return v === null || v === undefined ? '' : String(v) }
  return <table aria-label={label} lang="" dir="ltr" style={{ borderCollapse: 'collapse', fontFamily: 'monospace' }}>
    <tbody>{Array.from({ length: rows }, (_, r) => <tr key={r}>{Array.from({ length: cols }, (_, c) => {
      // Excel saves the index column and the header row with the values.
      const Cell = r === 0 || c === 0 ? 'th' : 'td'
      return <Cell key={c} style={{ border: '1px solid currentColor', padding: '2px 6px', textAlign: 'end', fontWeight: r === 0 || c === 0 ? 600 : 400 }}>{at(r, c)}</Cell>
    })}</tr>)}</tbody>
  </table>
}

const blobUrls = new WeakMap<Uint8Array, { url: string; uses: number }>()

function Picture({ image, label }: { image: RichImage; label: string }): ReactElement | null {
  const [url, setUrl] = useState<string>()
  useEffect(() => {
    if (!image.data || !image.mime || typeof URL.createObjectURL !== 'function') return
    const data = image.data
    // One blob URL per picture's bytes, however many cells show it: the reader hands cells that share a part the same
    // bytes. The URL is revoked when its last picture leaves.
    let shared = blobUrls.get(data)
    if (!shared) blobUrls.set(data, shared = { url: URL.createObjectURL(new Blob([data as BlobPart], { type: image.mime })), uses: 0 })
    shared.uses++
    setUrl(shared.url)
    const held = shared
    return () => { if (--held.uses === 0) { URL.revokeObjectURL(held.url); if (blobUrls.get(data) === held) blobUrls.delete(data) } }
  }, [image])
  return url ? <img src={url} alt={image.text || label} draggable={false} style={{ maxWidth: '100%', maxHeight: '40vh', display: 'block' }} /> : null
}

function Result({ result }: { result: PythonResult | undefined }): ReactElement | null {
  const t = useText(messages)
  if (!result) return null
  const image = result.image
  return <div data-officeview-python-result={result.kind}>
    {result.kind === 'object' && <p>{t('python.saved', { name: result.display })}</p>}
    {result.kind === 'object' && result.preview && <Preview table={result.preview} label={t('python.preview')} />}
    {image && <Picture image={image} label={t('python.picture')} />}
  </div>
}

function Cell({ cell, code }: { cell: PythonCell; code: string | undefined }): ReactElement {
  const t = useText(messages)
  return <li data-officeview-python-cell={cell.ref}>
    <p><strong lang="" dir="ltr">{`${cell.sheet}!${cell.ref}`}</strong>{' '}{t(cell.returns === 'object' ? 'python.object' : 'python.value')}{cell.args.length > 0 && <>{'. '}{t('python.reads', { refs: cell.args })}</>}</p>
    {code === undefined ? <p role="status">{t('python.noCode')}</p> : <Code text={code} />}
    {cell.hasSavedResult ? <Result result={cell.result} /> : <p>{t('python.noResult')}</p>}
  </li>
}

/** The button that shows a workbook's Python code and saved results, and the list itself. Nothing here runs code. */
export default function PythonPanel({ python, copy, print = true }: { python: PythonInfo; copy: boolean; /** False where the host denies printing: the panel then stays out of print output. */ print?: boolean }): ReactElement {
  // A new document never shows a previous document's code, even for one commit.
  const [active, setActive] = useState<PythonInfo>()
  const open = active === python
  if (active && !open) setActive(undefined)
  const t = useText(messages), said = useContext(TextContext)
  const prevent = copy ? undefined : (event: SyntheticEvent) => event.preventDefault()
  const start = python.initialization
  // Print guard while the panel is mounted and printing is denied: it hides this panel and no other. The panel sits
  // beside the viewer, outside the viewers' own guards.
  const instance = useId()
  useEffect(() => {
    if (print) return
    const host = globalThis.document
    const guard = host.createElement('style')
    guard.setAttribute('data-officeview-print-guard', '')
    guard.textContent = `@media print{[data-officeview-python-panel="${instance}"]{display:none!important}}`
    host.head.appendChild(guard)
    return () => guard.remove()
  }, [print, instance])
  return <div lang={said?.tag} data-officeview-python-panel={instance}>
    <button type="button" aria-expanded={open} style={said ? undefined : { visibility: 'hidden' }} onClick={() => setActive(() => open ? undefined : python)}>{t('python.button') || 'P'}</button>
    {open && <section aria-label={t('python.panel')} onCopyCapture={prevent} onCutCapture={prevent} onContextMenu={prevent} onDragStart={prevent}
      style={{ userSelect: copy ? 'text' : 'none', WebkitUserSelect: copy ? 'text' : 'none', maxHeight: '60vh', overflow: 'auto' }}>
      <p>{t('python.notRun')}</p>
      {python.unread && <p role="status">{t('python.unread')}</p>}
      {start && <details><summary>{t(start.userModified ? 'python.startupChanged' : 'python.startup')}</summary><Code text={start.code} /></details>}
      <ol style={{ paddingInlineStart: '1.5em' }}>{python.cells.slice(0, PANEL_CELLS).map((cell, i) => <Cell key={i} cell={cell} code={python.unread ? undefined : python.scripts[cell.script]} />)}</ol>
      {python.cellCount > Math.min(python.cells.length, PANEL_CELLS) && <p>{t('python.more', { count: python.cellCount - Math.min(python.cells.length, PANEL_CELLS) })}</p>}
    </section>}
  </div>
}
