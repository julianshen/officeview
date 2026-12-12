/**
 * Word page-break capture for tests/fixtures/word-page-breaks.
 *   bun scripts/word-page-breaks/capture.ts docx <legacy|modern> <out.docx>   the fixture document, for Word
 *   (open in Word, save as PDF; swiftc -O scripts/word-page-breaks/lines.swift -o lines; ./lines <pdf> > <out.txt>)
 *   bun scripts/word-page-breaks/capture.ts measure <legacy.txt> <modern.txt> <word version>   prints measurements.json
 * Each recorded line is Word's line text, the 1-based page it is on and the top of its text selection in pt from the
 * page top. Word reports a table row as one line, its cells' text joined with spaces.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { pageBreakDocx, type CompatMode } from '../../tests/fixtures/word-page-breaks/docs'

/** Word's page count, from the `pages N` line `lines` prints first (a blank page has no lines of its own). */
const pageCount = (path: string) => Number(readFileSync(path, 'utf8').match(/^pages (\d+)$/m)?.[1])
const lines = (path: string) => readFileSync(path, 'utf8').split('\n').flatMap(line => {
  const m = line.match(/^p(\d+) top=([\d.]+) (.+)$/)
  return m ? [{ text: m[3].trim(), page: Number(m[1]), topPt: Number(m[2]) }] : []
})

const [mode, a, b, version] = process.argv.slice(2)
if (mode === 'docx') {
  writeFileSync(b, await pageBreakDocx(a as CompatMode))
  console.log('wrote', b)
} else if (mode === 'measure') {
  console.log(JSON.stringify({ word: version, date: new Date().toISOString().slice(0, 10), pages: { legacy: pageCount(a), modern: pageCount(b) }, legacy: lines(a), modern: lines(b) }, null, 2))
} else {
  throw new Error('usage: capture.ts docx <legacy|modern> <out.docx> | measure <legacy.txt> <modern.txt> <version>')
}
