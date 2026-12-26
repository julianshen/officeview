import { useState, type ReactNode } from 'react'
import { tokenize, type Lang } from './highlight'
import { Icon } from './layout'

export type { Lang }

function highlight(code: string, lang: Lang): ReactNode[] {
  return tokenize(code, lang).map(([cls, text], key) => (cls ? <span key={key} className={cls}>{text}</span> : text))
}

const LABEL: Record<Lang, string> = { tsx: 'TSX', ts: 'TypeScript', css: 'CSS', bash: 'Terminal', http: 'HTTP', html: 'HTML' }

export function CopyButton({ text, className = 'copy' }: { text: string; className?: string }) {
  const [done, setDone] = useState(false)
  const copy = async () => {
    try {
      await navigator.clipboard.writeText(text)
      setDone(true)
      setTimeout(() => setDone(false), 1600)
    } catch { /* clipboard blocked */ }
  }
  return (
    <button className={className} onClick={() => void copy()} aria-label="Copy code">
      {done ? <Icon.check /> : <Icon.copy />}{done ? 'Copied' : 'Copy'}
    </button>
  )
}

export function Code({ children, lang = 'tsx', title }: { children: string; lang?: Lang; title?: string }) {
  const code = children.replace(/^\n+|\s+$/g, '')
  return (
    <div className="code">
      <div className="code-head">
        <span>{title ?? LABEL[lang]}</span>
        <CopyButton text={code} />
      </div>
      <pre><code>{highlight(code, lang)}</code></pre>
    </div>
  )
}
