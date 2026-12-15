/**
 * Word footnote capture for tests/fixtures/word-footnotes.
 *   bun scripts/word-footnotes/capture.ts docx <out.docx>   the fixture document, for Word
 *   (open in Word, save as PDF; swiftc -O scripts/word-page-breaks/lines.swift -o lines; ./lines <pdf> > <out.txt>)
 *   bun scripts/word-footnotes/capture.ts measure <out.txt> <word version>   prints measurements.json
 * Each recorded line is Word's line text, the 1-based page it is on and the top of its text selection in pt from the
 * page top.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { footnoteDocx } from '../../tests/fixtures/word-footnotes/docs'

const [mode, a, b] = process.argv.slice(2)
if (mode === 'docx') {
  writeFileSync(a, await footnoteDocx())
  console.log('wrote', a)
} else if (mode === 'measure') {
  const out = readFileSync(a, 'utf8')
  const lines = out.split('\n').flatMap(line => {
    const m = line.match(/^p(\d+) top=([\d.]+) (.+)$/)
    return m ? [{ text: m[3].trim(), page: Number(m[1]), topPt: Number(m[2]) }] : []
  })
  console.log(JSON.stringify({ word: b, date: new Date().toISOString().slice(0, 10), pages: Number(out.match(/^pages (\d+)$/m)?.[1]), lines }, null, 2))
} else {
  throw new Error('usage: capture.ts docx <out.docx> | measure <out.txt> <version>')
}
