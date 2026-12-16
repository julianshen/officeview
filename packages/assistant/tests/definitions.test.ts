import { describe, expect, it } from 'vitest'
import { createDocumentTools } from '../src/index'

const ALLOWED_KEYS = new Set(['type', 'properties', 'required', 'enum', 'minimum', 'description', 'additionalProperties'])
const NAMES = ['get_outline', 'get_text', 'get_cells', 'search', 'show_match', 'go_to', 'slideshow']

const { definitions } = createDocumentTools({ current: null })

function walk(schema: unknown, path: string, visit: (node: Record<string, unknown>, path: string) => void): void {
  if (typeof schema !== 'object' || schema === null || Array.isArray(schema)) return
  const node = schema as Record<string, unknown>
  visit(node, path)
  const props = node.properties
  if (props && typeof props === 'object') {
    for (const [key, child] of Object.entries(props)) walk(child, `${path}.properties.${key}`, visit)
  }
}

describe('tool definitions', () => {
  it('lists the seven tools, once each', () => {
    expect(definitions.map((d) => d.name)).toEqual(NAMES)
    expect(new Set(definitions.map((d) => d.name)).size).toBe(7)
  })

  it('has object schemas that refuse extra keys', () => {
    for (const d of definitions) {
      expect(d.input_schema.type, d.name).toBe('object')
      expect(d.input_schema.additionalProperties, d.name).toBe(false)
    }
  })

  it('keeps every schema flat: only the portable keywords, a single string type', () => {
    for (const d of definitions) {
      walk(d.input_schema, d.name, (node, path) => {
        for (const key of Object.keys(node)) expect(ALLOWED_KEYS.has(key), `${path}.${key}`).toBe(true)
        if ('type' in node) expect(typeof node.type, `${path}.type`).toBe('string')
        if ('required' in node) {
          expect(Array.isArray(node.required), `${path}.required`).toBe(true)
          for (const field of node.required as string[]) expect(Object.keys(node.properties as object), path).toContain(field)
        }
      })
    }
  })

  it('describes every property', () => {
    for (const d of definitions) {
      walk(d.input_schema, d.name, (node, path) => {
        const props = (node.properties ?? {}) as Record<string, Record<string, unknown>>
        for (const [key, child] of Object.entries(props)) {
          expect(typeof child.description, `${path}.${key}`).toBe('string')
          expect((child.description as string).length, `${path}.${key}`).toBeGreaterThan(0)
        }
      })
    }
  })

  it('round-trips through JSON unchanged', () => {
    expect(JSON.parse(JSON.stringify(definitions))).toEqual(definitions)
  })

  it('describes each tool in 1 to 600 characters', () => {
    for (const d of definitions) {
      expect(d.description.length, d.name).toBeGreaterThanOrEqual(1)
      expect(d.description.length, d.name).toBeLessThanOrEqual(600)
    }
  })

  it('says what each tool costs, in the words of its own cost class', () => {
    const READS = /reads (cell )?text/i
    const MOVES = /moves the person's view/i
    const STAYS = /does not move the person's view/i
    const cost: Record<string, RegExp[]> = {
      get_outline: [READS, STAYS],
      get_text: [READS, STAYS],
      get_cells: [READS, STAYS],
      search: [READS, MOVES],
      show_match: [MOVES, /reads no text/i],
      go_to: [MOVES, /reads no text/i],
      slideshow: [MOVES, /reads no text/i],
    }
    for (const d of definitions) {
      for (const phrase of cost[d.name]) expect(d.description, d.name).toMatch(phrase)
    }
  })

  it('warns that text may be refused, and that slideshow start may wait', () => {
    const byName = Object.fromEntries(definitions.map((d) => [d.name, d.description]))
    expect(byName.get_text).toMatch(/copy-protected|restricted/i)
    expect(byName.get_text).toMatch(/error/i)
    expect(byName.get_cells).toMatch(/copy-protected|restricted/i)
    expect(byName.get_cells).toMatch(/error/i)
    expect(byName.slideshow).toContain('120 seconds')
    expect(byName.slideshow).toContain('needs-user')
  })

  it('states what each slideshow action needs and answers', () => {
    const text = definitions.find((d) => d.name === 'slideshow')!.description
    expect(text).toMatch(/press Present/)
    expect(text).toMatch(/hidden slides included/)
    expect(text).toContain('no-such-page')
    expect(text).toContain('not-presenting')
    expect(text).toContain('already: true')
    expect(text).toContain('presenting: false')
  })

  it('interpolates the start wait into the slideshow description', () => {
    const tools = createDocumentTools({ current: null }, { limits: { slideshowStartMs: 30000 } })
    expect(tools.definitions.find((d) => d.name === 'slideshow')!.description).toContain('30 seconds')
  })

  it('states the default caps and the preferred alternative', () => {
    const byName = Object.fromEntries(definitions.map((d) => [d.name, d.description]))
    expect(byName.get_text).toContain('8000')
    expect(byName.get_text).toContain('next_offset')
    expect(byName.get_cells).toContain('500')
    expect(byName.search).toContain('20')
    expect(byName.get_outline).toContain('200')
    expect(byName.get_text).toMatch(/`search`/)
    expect(byName.search).toMatch(/`show_match`/)
  })

  it('reflects overridden limits in the descriptions', () => {
    const tools = createDocumentTools({ current: null }, { limits: { textChars: 1234, cells: 77 } })
    const byName = Object.fromEntries(tools.definitions.map((d) => [d.name, d.description]))
    expect(byName.get_text).toContain('1234')
    expect(byName.get_cells).toContain('77')
  })

  it('takes a sheet by name or by 1-based number', () => {
    const props = (name: string) => (definitions.find((d) => d.name === name)!.input_schema.properties as Record<string, Record<string, unknown>>)
    for (const name of ['get_cells', 'go_to']) {
      expect(props(name).sheet.type).toBe('string')
      expect(props(name).sheet_number.type).toBe('integer')
      expect(props(name).sheet_number.minimum).toBe(1)
    }
  })

  it('hands the host its own copy: editing a definition changes nothing else', async () => {
    const tools = createDocumentTools({ current: null })
    const props = (name: string) => tools.definitions.find((d) => d.name === name)!.input_schema.properties as Record<string, Record<string, unknown>>
    expect(props('get_text').page).not.toBe(props('go_to').page)
    expect(props('get_text').page).not.toBe(props('get_text').slide)
    props('get_text').page.type = 'string'
    props('get_text').page.minimum = 99
    delete (tools.definitions.find((d) => d.name === 'get_text')!.input_schema as Record<string, unknown>).additionalProperties
    expect(props('go_to').page.type).toBe('integer')
    expect(props('go_to').page.minimum).toBe(1)
    expect(await tools.run('get_text', { page: 1 })).toMatchObject({ error: 'no-viewer' })
    expect(await tools.run('get_text', { page: 1, extra: 1 })).toMatchObject({ error: 'bad-input' })
    expect(createDocumentTools({ current: null }).definitions).toEqual(definitions)
  })
})

describe('definitions say what a running show does', () => {
  const byName = Object.fromEntries(createDocumentTools({ current: null }).definitions.map((d) => [d.name, d.description]))

  it('slideshow: a step that ends the show answers presenting: false', () => {
    expect(byName.slideshow).toMatch(/next, previous and go_to answer presenting: false when the step ends the show/)
  })

  it("go_to: during a show it moves the view behind the show and reports the show's slide; slideshow go_to moves the show", () => {
    expect(byName.go_to).toContain('behind the show')
    expect(byName.go_to).toContain('slideshow go_to')
  })

  it('get_cells: says the unavailable list is capped too', () => {
    expect(byName.get_cells).toMatch(/unavailable/)
    expect(byName.get_cells).toMatch(/500 cells and 500 unavailable/)
  })
})

describe('get_outline names hidden slides', () => {
  it('says the outline lists hidden slides', () => {
    const d = createDocumentTools({ current: null }).definitions.find((x) => x.name === 'get_outline')!
    expect(d.description).toMatch(/hidden slides/)
  })
})
