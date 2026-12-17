/**
 * Word footnote capture for tests/fixtures/word-footnotes.
 *   bun scripts/word-footnotes/capture.ts docx <out.docx> [48]   the fixture document, for Word (48: 24 pt separator paragraphs)
 *   (open in Word, save as PDF; swiftc -O scripts/word-page-breaks/lines.swift -o lines; ./lines <pdf> > <out.txt>)
 *   bun scripts/word-footnotes/capture.ts measure <out.txt> <separator48.txt> <word version>   prints measurements.json
 * `separator48` is the same document with 24 pt separator paragraphs; only its first eight pages (cases A–D) are kept.
 * Each recorded line is Word's line text, the 1-based page it is on and the top of its text selection in pt from the
 * page top.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { footnoteDocx } from '../../tests/fixtures/word-footnotes/docs'

const read = (path: string) => {
  const out = readFileSync(path, 'utf8')
  const lines = out.split('\n').flatMap(line => {
    const m = line.match(/^p(\d+) top=([\d.]+) (.+)$/)
    return m ? [{ text: m[3].trim(), page: Number(m[1]), topPt: Number(m[2]) }] : []
  })
  return { pages: Number(out.match(/^pages (\d+)$/m)?.[1]), lines }
}
const [mode, a, b, c] = process.argv.slice(2)
if (mode === 'docx') {
  writeFileSync(a, await footnoteDocx(b === '48' ? 48 : 24))
  console.log('wrote', a)
} else if (mode === 'measure') {
  const main = read(a), big = read(b)
  console.log(JSON.stringify({ word: c, date: new Date().toISOString().slice(0, 10), pages: main.pages, lines: main.lines, separator48: { pages: big.pages, lines: big.lines.filter(line => line.page <= 8) } }, null, 2))
} else {
  throw new Error('usage: capture.ts docx <out.docx> [48] | measure <out.txt> <separator48.txt> <version>')
}
