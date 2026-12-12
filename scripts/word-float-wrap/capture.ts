/**
 * Word float-wrap capture for tests/fixtures/word-float-wrap.
 *   bun scripts/word-float-wrap/capture.ts docx <out.docx>          the fixture document (case N on page N), for Word
 *   (open it in Word, save as PDF; swiftc -O scripts/word-float-wrap/lines.swift -o lines; ./lines <pdf> > <out.txt>)
 *   bun scripts/word-float-wrap/capture.ts measure <out.txt> <word version>   prints measurements.json
 * Each recorded line is Word's line text and the top, left and right of its text selection in pt, under its case.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { FLOAT_CASES, floatWrapDocx } from '../../tests/fixtures/word-float-wrap/docs'

const [mode, path, version] = process.argv.slice(2)
if (mode === 'docx') {
  writeFileSync(path, await floatWrapDocx())
  console.log('wrote', path)
} else if (mode === 'measure') {
  const text = readFileSync(path, 'utf8')
  const pages = Number(text.match(/^pages (\d+)$/m)?.[1])
  if (pages !== FLOAT_CASES.length) throw new Error(`Word printed ${pages} pages for ${FLOAT_CASES.length} cases`)
  const cases: Record<string, Array<{ text: string; topPt: number; leftPt: number; rightPt: number }>> = Object.fromEntries(FLOAT_CASES.map(c => [c.name, []]))
  for (const line of text.split('\n')) {
    const m = line.match(/^p(\d+) top=([\d.]+) left=([\d.]+) right=([\d.]+) (.+)$/)
    if (m) cases[FLOAT_CASES[Number(m[1]) - 1].name].push({ text: m[5].trim(), topPt: Number(m[2]), leftPt: Number(m[3]), rightPt: Number(m[4]) })
  }
  console.log(JSON.stringify({ word: version, date: new Date().toISOString().slice(0, 10), cases }, null, 2))
} else {
  throw new Error('usage: capture.ts docx <out.docx> | measure <out.txt> <version>')
}
