import type { ToolDefinition, ToolError, ToolName } from './types'

type Property = { type: string; enum?: string[]; minimum?: number }
type Schema = { properties: Record<string, Property>; required?: string[] }

export type Validation = { ok: true; input: Record<string, unknown> } | { ok: false; error: ToolError }

const EXACTLY_ONE: Partial<Record<ToolName, readonly string[]>> = {
  get_text: ['page', 'slide'],
  get_cells: ['sheet', 'sheet_number'],
  go_to: ['page', 'slide', 'sheet', 'sheet_number'],
}

export function show(value: unknown): string {
  switch (typeof value) {
    case 'string':
      return JSON.stringify(value.length > 40 ? `${value.slice(0, 40)}…` : value)
    case 'number':
    case 'boolean':
    case 'undefined':
      return String(value)
    case 'bigint':
      return `${value}n`
    case 'symbol':
      return 'a symbol'
    case 'function':
      return 'a function'
    default:
      return value === null ? 'null' : kindOfObject(value as object)
  }
}

/** 'an array' or 'an object'; a revoked proxy, whose inspection throws, is 'an object'. */
function kindOfObject(value: object): string {
  try {
    return Array.isArray(value) ? 'an array' : 'an object'
  } catch {
    return 'an object'
  }
}

function joined(names: readonly string[]): string {
  return names.map((n) => `"${n}"`).join(', ')
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  if (typeof value !== 'object' || value === null) return false
  const proto = Object.getPrototypeOf(value)
  return proto === Object.prototype || proto === null
}

function checkProperty(tool: string, field: string, spec: Property, value: unknown): string | null {
  const got = `got ${show(value)}`
  switch (spec.type) {
    case 'integer':
      if (typeof value !== 'number' || !Number.isSafeInteger(value)) return `${tool}: "${field}" must be a whole number, ${got}.`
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

function check(def: ToolDefinition, input: unknown): Validation {
  const tool = def.name
  if (!isPlainObject(input)) {
    return failure(`${tool}: the input must be a plain JSON object, got ${show(input)}.`)
  }
  const own = new Map(Object.entries(input))
  const schema = def.input_schema as Schema
  const known = Object.keys(schema.properties)

  const extra = [...own.keys()].filter((key) => !Object.prototype.hasOwnProperty.call(schema.properties, key))
  if (extra.length > 0) {
    const allowed = known.length > 0 ? `Allowed fields: ${joined(known)}.` : 'This tool takes no fields.'
    return failure(`${tool}: unknown field ${joined(extra)}. ${allowed}`)
  }

  for (const field of schema.required ?? []) {
    if (own.get(field) === undefined) return failure(`${tool}: "${field}" is required.`)
  }

  const clean: Record<string, unknown> = {}
  for (const field of known) {
    const value = own.get(field)
    if (value === undefined) continue
    const spec = schema.properties[field]
    const problem = checkProperty(tool, field, spec, value) ?? checkEnum(tool, field, spec, value)
    if (problem) return failure(problem)
    clean[field] = typeof value === 'number' ? value + 0 : value
  }

  const exclusive = EXACTLY_ONE[tool as ToolName]
  if (exclusive) {
    const given = exclusive.filter((field) => clean[field] !== undefined)
    if (given.length !== 1) {
      const which = given.length === 0 ? 'none was given' : `${joined(given)} were all given`
      return failure(`${tool}: pass exactly one of ${joined(exclusive)}; ${which}.`)
    }
  }

  if (tool === 'slideshow' && clean.action === 'go_to' && clean.slide === undefined) {
    return failure(`${tool}: "slide" is required when "action" is "go_to".`)
  }

  return { ok: true, input: clean }
}

export function validateInput(def: ToolDefinition, input: unknown): Validation {
  try {
    return check(def, input)
  } catch {
    return failure(`${def.name}: the input could not be read.`)
  }
}
