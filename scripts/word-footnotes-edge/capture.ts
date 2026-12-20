/**
 * Word capture for tests/fixtures/word-footnotes-edge.
 *   bun scripts/word-footnotes-edge/capture.ts docx <doc> <out.docx> [contsepHalfPoints]   one document, for Word
 *   (open in Word, save as PDF; swiftc -O scripts/word-page-breaks/lines.swift -o lines; ./lines <pdf> > <lines.txt>)
 *   bun scripts/word-footnotes-edge/capture.ts measure <doc> <lines.txt> <word version>   prints { word, date, pages, lines }
 * `measurements.json` maps each document (main, title-one, title-default, endnote-fit, endnote-over, contsep) to one
 * printed object. Each line is Word's line text, the 1-based page it is on and the top of its text selection in pt from
 * the page top.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { DOCS, edgeDocx, type EdgeDoc } from '../../tests/fixtures/word-footnotes-edge/docs'

const docName = (name: string): EdgeDoc => {
  if (!(name in DOCS)) throw new Error(`unknown document ${name}; one of ${Object.keys(DOCS).join(', ')}`)
  return name as EdgeDoc
}
const [mode, doc, a, b] = process.argv.slice(2)
if (mode === 'docx') {
  writeFileSync(a, await edgeDocx(docName(doc), b === undefined ? undefined : Number(b)))
  console.log('wrote', a)
} else if (mode === 'measure') {
  docName(doc)
  const out = readFileSync(a, 'utf8')
  const lines = out.split('\n').flatMap(line => {
    const m = line.match(/^p(\d+) top=([\d.]+) (.+)$/)
    return m ? [{ text: m[3].trim(), page: Number(m[1]), topPt: Number(m[2]) }] : []
  })
  console.log(JSON.stringify({ word: b, date: new Date().toISOString().slice(0, 10), pages: Number(out.match(/^pages (\d+)$/m)?.[1]), lines }, null, 2))
} else {
  throw new Error('usage: capture.ts docx <doc> <out.docx> [contsepHalfPoints] | measure <doc> <lines.txt> <version>')
}
