import { useEffect, useMemo, useState } from 'react'
import { OfficeFile, type ShapingOptions } from 'officeview'

// The document is set in Arial. Liberation Sans has the same metrics and can be shipped, so Arial is drawn with it.
const FACES = [
  { file: 'LiberationSans-Regular.ttf' },
  { file: 'LiberationSans-Bold.ttf', bold: true },
  { file: 'LiberationSans-Italic.ttf', italic: true },
  { file: 'LiberationSans-BoldItalic.ttf', bold: true, italic: true },
]

/** Shape a Word document with HarfBuzz, in fonts you ship, so it looks the same in every browser. */
export default function ShapedText({ url }: { url: string }) {
  // Create the source once: a new object on every render would reload the file.
  const source = useMemo(() => ({ url }), [url])
  const [shaping, setShaping] = useState<ShapingOptions>()
  const [on, setOn] = useState(true)
  const [failed, setFailed] = useState(false)

  useEffect(() => {
    let live = true
    const fonts = new URL('fonts/', new URL(url, location.href))
    Promise.all(FACES.map(async ({ file, bold, italic }) => {
      const response = await fetch(new URL(file, fonts))
      if (!response.ok) throw new Error(`${file}: ${response.status}`)
      return { family: 'Liberation Sans', bold, italic, data: await response.arrayBuffer() }
    })).then(
      // Set once: the options object must keep its identity, or the document is laid out again.
      (list) => { if (live) setShaping({ fonts: list, aliases: { Arial: 'Liberation Sans' } }) },
      // Without the fonts the browser draws the text.
      () => { if (live) setFailed(true) },
    )
    return () => { live = false }
  }, [url])

  return (
    <div style={{ height: '100%', display: 'flex', flexDirection: 'column' }}>
      <label style={{ display: 'flex', gap: 8, alignItems: 'center', padding: 12, borderBottom: '1px solid #e1dfdd', font: '14px system-ui' }}>
        <input type="checkbox" checked={on} onChange={(e) => setOn(e.target.checked)} disabled={!shaping} />
        Shape with HarfBuzz {shaping ? '' : failed ? '(fonts did not load: drawn by the browser)' : '(loading fonts…)'}
      </label>
      <OfficeFile data={source} shaping={on ? shaping : undefined} />
    </div>
  )
}
