/** Run: bun scripts/search-across-lines/bench.ts [path/to/largest.docx]
 * Measurement only (not wired into tests, sets no threshold). Times
 * buildTextIndex plus findMatches on two Word documents, best of 5 each:
 * the document given on the command line (default: the largest .docx in the
 * corpus directory, if there is one), a generated 300-paragraph document and a
 * generated document of one 20,000-word paragraph. Queries: 'the' (single-line
 * hits), 'e' (a one-character query: many hits per paragraph) and one phrase
 * that crosses a line wrap (last word of a line + first word of the next line
 * of the same paragraph). Run it on a base checkout and on a branch to compare. */
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { findMatches, buildTextIndex, type TextIndex } from '../../src/core/search'
import { getPaintables } from '../../src/render/paint'
import { OfficePackage } from '../../src/core/zip'
import { parseDocx } from '../../src/docx/parse'
import { buildDocx } from '../../src/testdata/ooxml-builders'

const RUNS = 5
const corpus = fileURLToPath(new URL('../../corpus', import.meta.url))

function largestCorpusDocx(): string | undefined {
  if (!existsSync(corpus)) return undefined
  const files = readdirSync(corpus).filter(f => f.endsWith('.docx') && !f.startsWith('~$'))
  return files.map(f => join(corpus, f)).sort((a, b) => statSync(b).size - statSync(a).size)[0]
}

async function generated(): Promise<Uint8Array> {
  const sentence = 'The quick brown fox jumps over the lazy dog. Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. '
  const paras = Array.from({ length: 300 }, (_, i) => ({ runs: [{ text: `Paragraph ${i + 1}. ${sentence.repeat(4 + (i % 5))}` }] }))
  return buildDocx(paras)
}

async function longParagraph(): Promise<Uint8Array> {
  const words = ['alpha', 'bravo', 'charlie', 'delta', 'echo', 'foxtrot', 'golf', 'hotel', 'india', 'juliet', 'the']
  return buildDocx([{ runs: [{ text: Array.from({ length: 20_000 }, (_, i) => words[(i * 7) % words.length]).join(' ') }] }])
}

/** A phrase that straddles a line wrap: the last word of one line and the first word of the next. */
function wrapQuery(index: TextIndex): string {
  for (const page of index.pages) {
    for (let i = 0; i + 1 < page.lines.length; i++) {
      const last = page.lines[i].text.trim().split(/\s+/).pop() ?? ''
      const first = page.lines[i + 1].text.trim().split(/\s+/)[0] ?? ''
      if (/^[A-Za-z]{4,}$/.test(last) && /^[A-Za-z]{4,}$/.test(first)) return `${last} ${first}`
    }
  }
  return 'dolor sit'
}

async function measure(name: string, bytes: Uint8Array): Promise<void> {
  const doc = await parseDocx(await OfficePackage.load(bytes))
  const paintables = await getPaintables(doc)
  const index = await buildTextIndex(paintables)
  const phrase = wrapQuery(index)
  const time = async (label: string, run: () => Promise<number> | number) => {
    const ms: number[] = []
    let count = await run() // untimed warm-up: JIT and font caches
    for (let i = 0; i < RUNS; i++) {
      const started = performance.now()
      count = await run()
      ms.push(performance.now() - started)
    }
    ms.sort((a, b) => a - b)
    console.log(JSON.stringify({ doc: name, bytes: bytes.length, pages: paintables.length, op: label, matches: count, bestMs: +ms[0].toFixed(1), medianMs: +ms[2].toFixed(1), worstMs: +ms[RUNS - 1].toFixed(1) }))
  }
  await time('buildTextIndex + findMatches("the")', async () => findMatches(await buildTextIndex(paintables), 'the').length)
  await time('buildTextIndex', async () => (await buildTextIndex(paintables)).pages.length)
  await time('findMatches("the") on a built index', () => findMatches(index, 'the').length)
  await time('findMatches("e") on a built index', () => findMatches(index, 'e').length)
  await time(`findMatches(${JSON.stringify(phrase)}) across a wrap`, () => findMatches(index, phrase).length)
  paintables.dispose()
}

const given = process.argv[2] ?? largestCorpusDocx()
if (given) await measure(given.split('/').pop()!, new Uint8Array(readFileSync(given)))
await measure('generated-300-paragraphs', await generated())
await measure('generated-one-20000-word-paragraph', await longParagraph())
