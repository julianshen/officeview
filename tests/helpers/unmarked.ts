/** What a reader sees or hears that did not come from a message, on a page shown with `src/debug/marked.ts`. */
const SPOKEN = ['aria-label', 'title', 'placeholder', 'alt', 'aria-description', 'aria-valuetext', 'aria-roledescription']

/** Two letters in a row are a word; a sign, a number or a single letter reads the same in every language. */
function isPlain(text: string): boolean {
  let rest = text
  for (let next = ''; next !== rest;) { next = rest; rest = rest.replace(/⟦[^⟦⟧]*⟧/g, '') }
  return /\p{L}{2,}/u.test(rest)
}

/** `documentText` selects the elements whose text belongs to the file. */
export function unmarked(root: Element, documentText?: string): string[] {
  const found: string[] = []
  const visit = (el: Element): void => {
    if (el.matches('style, script') || (documentText && el.matches(documentText))) return
    for (const name of SPOKEN) { const value = el.getAttribute(name); if (value && isPlain(value)) found.push(`${name}: ${value}`) }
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
