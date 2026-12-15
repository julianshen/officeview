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

  it('describes each tool in 1 to 600 characters and says what it costs', () => {
    for (const d of definitions) {
      expect(d.description.length, d.name).toBeGreaterThanOrEqual(1)
      expect(d.description.length, d.name).toBeLessThanOrEqual(600)
      expect(d.description, d.name).toMatch(/reads (the )?(page |document |cell )?text|reads cells|moves the person's view|does not move the person's view/i)
    }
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
})
