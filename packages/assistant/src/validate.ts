import type { ToolDefinition, ToolError, ToolName } from './types'

type Property = { type: string; enum?: string[]; minimum?: number }
type Schema = { properties: Record<string, Property>; required?: string[] }

export type Validation = { ok: true; input: Record<string, unknown> } | { ok: false; error: ToolError }

const EXACTLY_ONE: Partial<Record<ToolName, readonly string[]>> = {
  get_text: ['page', 'slide'],
  get_cells: ['sheet', 'sheet_number'],
  go_to: ['page', 'slide', 'sheet', 'sheet_number'],
}

function show(value: unknown): string {
  if (value === undefined) return 'undefined'
  if (typeof value === 'number') return String(value)
  const text = JSON.stringify(value)
  return text.length > 40 ? `${text.slice(0, 40)}…` : text
}

function joined(names: readonly string[]): string {
  return names.map((n) => `"${n}"`).join(', ')
}

function checkProperty(tool: string, field: string, spec: Property, value: unknown): string | null {
  const got = `got ${show(value)}`
  switch (spec.type) {
    case 'integer':
      if (typeof value !== 'number' || !Number.isInteger(value)) return `${tool}: "${field}" must be a whole number, ${got}.`
      if (spec.minimum !== undefined && value < spec.minimum) {
        const counting = spec.minimum === 1 ? ' (numbers count from 1)' : ''
        return `${tool}: "${field}" must be at least ${spec.minimum}${counting}, ${got}.`
      }
      return null
    case 'string':
      return typeof value === 'string' ? null : `${tool}: "${field}" must be a string, ${got}.`
    case 'boolean':
      return typeof value === 'boolean' ? null : `${tool}: "${field}" must be true or false, ${got}.`
    default:
      return null
  }
}

function checkEnum(tool: string, field: string, spec: Property, value: unknown): string | null {
  if (!spec.enum || spec.enum.includes(value as string)) return null
  return `${tool}: "${field}" must be one of ${joined(spec.enum)}, got ${show(value)}.`
}

function failure(message: string): Validation {
  return { ok: false, error: { error: 'bad-input', message } }
}

export function validateInput(def: ToolDefinition, input: unknown): Validation {
  const tool = def.name
  if (typeof input !== 'object' || input === null || Array.isArray(input)) {
    return failure(`${tool}: the input must be a JSON object, got ${Array.isArray(input) ? 'an array' : input === null ? 'null' : typeof input}.`)
  }
  const record = input as Record<string, unknown>
  const schema = def.input_schema as Schema
  const known = Object.keys(schema.properties)

  const extra = Object.keys(record).filter((key) => !Object.prototype.hasOwnProperty.call(schema.properties, key))
  if (extra.length > 0) {
    const allowed = known.length > 0 ? `Allowed fields: ${joined(known)}.` : 'This tool takes no fields.'
    return failure(`${tool}: unknown field ${joined(extra)}. ${allowed}`)
  }

  for (const field of schema.required ?? []) {
    if (record[field] === undefined) return failure(`${tool}: "${field}" is required.`)
  }

  for (const field of known) {
    const value = record[field]
    if (value === undefined) continue
    const spec = schema.properties[field]
    const problem = checkProperty(tool, field, spec, value) ?? checkEnum(tool, field, spec, value)
    if (problem) return failure(problem)
  }

  const exclusive = EXACTLY_ONE[tool as ToolName]
  if (exclusive) {
    const given = exclusive.filter((field) => record[field] !== undefined)
    if (given.length !== 1) {
      const which = given.length === 0 ? 'none was given' : `${joined(given)} were all given`
      return failure(`${tool}: pass exactly one of ${joined(exclusive)}; ${which}.`)
    }
  }

  if (tool === 'slideshow' && record.action === 'go_to' && record.slide === undefined) {
    return failure(`${tool}: "slide" is required when "action" is "go_to".`)
  }

  return { ok: true, input: record }
}
