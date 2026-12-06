/**
 * Where a document's equations are, read from the model alone (no math package), so the eager viewer code can ask
 * before it loads the font.
 */
import type { DocxBlock, DocxDocument, DocxParagraph } from './types'

const paragraphHasMath = (paragraph: DocxParagraph): boolean => paragraph.runs.some(run => run.math !== undefined) || !!paragraph.inline?.some(item => item.kind === 'math')

/** True when a paragraph or a table-cell paragraph among `blocks` has a run carrying an equation. */
export function blocksHaveMath(blocks: DocxBlock[] | undefined): boolean {
  return (blocks ?? []).some(block => block.kind === 'p' ? paragraphHasMath(block.paragraph) : block.table.rows.some(row => row.cells.some(cell => cell.paragraphs.some(paragraphHasMath))))
}

/** True when a run in the body, a table, a header, a footer or a note carries an equation. */
export function docHasMath(doc: DocxDocument): boolean {
  for (const section of doc.sections) {
    if (blocksHaveMath(section.blocks ?? section.paragraphs.map(paragraph => ({ kind: 'p', paragraph })))) return true
    for (const kind of ['header', 'footer', 'firstHeader', 'firstFooter'] as const) {
      if (blocksHaveMath(section[`${kind}Blocks`] ?? section[kind]?.map(paragraph => ({ kind: 'p', paragraph })))) return true
    }
  }
  return [...(doc.footnotes ?? []), ...(doc.endnotes ?? [])].some(note => blocksHaveMath(note.blocks))
}

const blockParagraphs = function* (blocks: DocxBlock[] | undefined): Generator<DocxParagraph> {
  for (const block of blocks ?? []) {
    if (block.kind === 'p') yield block.paragraph
    else for (const row of block.table.rows) for (const cell of row.cells) yield* cell.paragraphs
  }
}

/** Every paragraph of the body, its tables, the headers and footers and the notes (each once). */
export function* documentParagraphs(doc: DocxDocument): Generator<DocxParagraph> {
  const seen = new Set<DocxParagraph>()
  const once = function* (paragraphs: Iterable<DocxParagraph>): Generator<DocxParagraph> {
    for (const paragraph of paragraphs) if (!seen.has(paragraph)) { seen.add(paragraph); yield paragraph }
  }
  const asBlocks = (paragraphs: DocxParagraph[] | undefined): DocxBlock[] | undefined => paragraphs?.map(paragraph => ({ kind: 'p', paragraph }))
  for (const section of doc.sections) {
    yield* once(blockParagraphs(section.blocks ?? asBlocks(section.paragraphs)))
    for (const kind of ['header', 'footer', 'firstHeader', 'firstFooter'] as const) yield* once(blockParagraphs(section[`${kind}Blocks`] ?? asBlocks(section[kind])))
  }
  for (const note of [...(doc.footnotes ?? []), ...(doc.endnotes ?? [])]) yield* once(blockParagraphs(note.blocks))
}
