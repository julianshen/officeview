import type { DocumentToolsLimits, ToolDefinition } from './types'

const pageNumber = () => ({ type: 'integer', minimum: 1, description: 'Page number, counting from 1.' })
const slideNumber = () => ({ type: 'integer', minimum: 1, description: 'Slide number, counting from 1.' })
const sheetName = () => ({ type: 'string', description: 'Sheet name, exactly as get_outline lists it.' })
const sheetNumber = () => ({ type: 'integer', minimum: 1, description: 'Sheet number, counting from 1 in the order get_outline lists them.' })

function schema(properties: Record<string, unknown>, required?: string[]): Record<string, unknown> {
  return required ? { type: 'object', properties, required, additionalProperties: false } : { type: 'object', properties, additionalProperties: false }
}

export function createDefinitions(limits: DocumentToolsLimits): ToolDefinition[] {
  return [
    {
      name: 'get_outline',
      description:
        `Lists the open document: its kind, how many pages, slides or sheets it has, its headings, slide titles or sheet names, and a deck's hidden slides (each list at most ${limits.outlineItems}, with a truncated flag). ` +
        `Reads text but does not move the person's view. Call it first to learn the numbers and names the other tools take. ` +
        `copy_allowed false means the document's text is protected and no tool will return it.`,
      input_schema: schema({}),
    },
    {
      name: 'get_text',
      description:
        `Returns the text of one page of a document or one slide of a deck. Pass exactly one of page or slide. ` +
        `Reads text and does not move the person's view unless reveal is true, which scrolls to it. ` +
        `Returns at most ${limits.textChars} characters; when truncated is true, call again with offset set to next_offset. ` +
        `A copy-protected or restricted document answers an error instead of text. Each call reads the page again and, on a streamed document, counts against the server's copy quota. ` +
        `To find a word, use \`search\` before reading pages one by one. For sheets use \`get_cells\`.`,
      input_schema: schema(
        {
          page: pageNumber(),
          slide: slideNumber(),
          offset: { type: 'integer', minimum: 0, description: 'Character position to continue from, taken from a previous next_offset. Default 0.' },
          reveal: { type: 'boolean', description: "Set true to also move the person's view to this page. Default false." },
        },
      ),
    },
    {
      name: 'get_cells',
      description:
        `Returns the non-empty cells of a range in a spreadsheet, as displayed, in row order, with cell references like B2. Pass exactly one of sheet (name) or sheet_number, and a range such as A1:D20. ` +
        `Reads cell text and does not move the person's view unless reveal is true. Returns at most ${limits.cells} cells and ${limits.cells} unavailable references; when truncated is true, ask for a smaller range. ` +
        `A copy-protected or restricted document answers an error instead of text. Formula cells that cannot be shown are listed in unavailable. To find a value, use \`search\` first.`,
      input_schema: schema(
        {
          sheet: sheetName(),
          sheet_number: sheetNumber(),
          range: { type: 'string', description: 'An A1 cell or range, for example B2 or A1:D20.' },
          reveal: { type: 'boolean', description: "Set true to also move the person's view to this range. Default false." },
        },
        ['range'],
      ),
    },
    {
      name: 'search',
      description:
        `Searches the whole document for text and returns the total and up to ${limits.searchMatches} matches (truncated says some were left out), each with a 1-based match number, its page, slide or sheet, the cell on a sheet, and a short snippet when the document allows copying text. ` +
        `Reads text and moves the person's view: the matches are highlighted for them. ` +
        `Use it to locate a word before reading anything, then \`show_match\` to bring one match into view or \`get_text\` to read its page.`,
      input_schema: schema(
        {
          query: { type: 'string', description: 'The text to look for. Plain text, not a pattern.' },
          case_sensitive: { type: 'boolean', description: 'Set true to match case. Default false.' },
        },
        ['query'],
      ),
    },
    {
      name: 'show_match',
      description:
        `Scrolls the person's view to one match of the last \`search\` and highlights it. Takes the 1-based match number from that search. ` +
        `Moves the person's view and reads no text; answers the match number and the page, slide or sheet it is on. If the document or the search has changed since, it says so and you should search again.`,
      input_schema: schema({ match: { type: 'integer', minimum: 1, description: 'Match number from the last search, counting from 1.' } }, ['match']),
    },
    {
      name: 'go_to',
      description:
        `Moves the person's view to a page, slide or sheet. Pass exactly one of page, slide, sheet (name) or sheet_number. ` +
        `Moves the person's view and reads no text; answers the new position (page, slide or sheet, how many there are, and whether a slideshow is running). During a slideshow it moves the view behind the show and reports the show's slide; use slideshow go_to to move the show. To read a page without moving the view, use \`get_text\`.`,
      input_schema: schema({ page: pageNumber(), slide: slideNumber(), sheet: sheetName(), sheet_number: sheetNumber() }),
    },
    {
      name: 'slideshow',
      description:
        `Runs a deck's slideshow: start, next, previous, go_to (needs slide) or exit. ` +
        `Moves the person's view and reads no text. Slide numbers count from 1 with hidden slides included; go_to a hidden or missing slide answers no-such-page. ` +
        `start needs the person to press Present: it waits up to ${Math.round(limits.slideshowStartMs / 1000)} seconds, then answers needs-user. ` +
        `Actions answer the slide and presenting: true (start adds already: true if a show was running); exit answers presenting: false, ` +
        `and next, previous and go_to answer presenting: false when the step ends the show. With no show they answer not-presenting.`,
      input_schema: schema(
        {
          action: { type: 'string', enum: ['start', 'next', 'previous', 'go_to', 'exit'], description: 'What to do. go_to needs slide; start may take slide to begin there.' },
          slide: { type: 'integer', minimum: 1, description: 'Slide number, counting from 1. Required for go_to, optional for start.' },
        },
        ['action'],
      ),
    },
  ]
}
