/** What a reader sees or hears that did not come from a message, on a page shown with `src/debug/marked.ts`. */
const SPOKEN = ['aria-label', 'title', 'placeholder', 'alt', 'aria-description', 'aria-valuetext', 'aria-roledescription']
/** Two letters in a row are a word; a sign, a number or a single letter reads the same in every language. */
const WORD = /\p{L}{2,}/u

/** Tells whether a text has a word outside the marks. A sentence can go on in the next element, so the depth is kept. */
function reader(): (text: string) => boolean {
  let depth = 0
  return (text) => {
    let outside = ''
    for (const c of text) {
      if (c === '⟦') depth++
      outside += depth ? ' ' : c
      if (c === '⟧') depth--
    }
    return WORD.test(outside)
  }
}

/** `documentText` selects the elements whose text belongs to the file. */
export function unmarked(root: Element, documentText?: string): string[] {
  const found: string[] = []
  const isPlain = reader()
  const visit = (el: Element): void => {
    if (el.matches('style, script') || (documentText && el.matches(documentText))) return
    for (const name of SPOKEN) { const value = el.getAttribute(name); if (value && reader()(value)) found.push(`${name}: ${value}`) }
    // Neighbouring text nodes read as one text.
    let run = ''
    const flush = () => { if (isPlain(run)) found.push(run.replace(/\s+/g, ' ').trim()); run = '' }
    for (const node of el.childNodes) {
      if (node.nodeType === 3) run += node.nodeValue
      else if (node.nodeType === 1) { flush(); visit(node as Element) }
    }
    flush()
  }
  visit(root)
  return found
}
