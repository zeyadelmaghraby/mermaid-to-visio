// "items[i]/status/id | Integer($int64) | - | R" rows <-> OpenAPI schemas.
import type { Row } from './cards'
import { Num } from './sample'

export interface Schema {
  type?: string; format?: string; title?: string; description?: string; minLength?: number; maxLength?: number; minimum?: number; maximum?: number
  exclusiveMinimum?: boolean; exclusiveMaximum?: boolean; enum?: unknown[]; default?: unknown; required?: string[]; properties?: Record<string, Schema>; items?: Schema
  example?: unknown; allOf?: Schema[]; 'x-data-type'?: string; 'x-allowed-values'?: string; 'x-usage'?: string
}

const compact = (text: string) => text.toLowerCase().replace(/[\s$]/g, '').replace(/–/g, ',')
// decimal(20, 2) -> Decimal (20,2)
export const pretty = (text: string) => text.trim().replace(/\s+/g, ' ').replace(/^(\w+)\s*\(\s*([^)]*?)\s*\)$/, (_, name: string, size: string) => `${name} (${size.replace(/\s*,\s*/g, ',')})`).replace(/^./, (first) => first.toUpperCase())
export function typeSchema(source: string): Schema {
  const text = compact(source)
  const list = /^(?:list|array)(?:of|\[|<)(.+?)[\]>]?$/.exec(text)
  if (list) { const inner = /[[<](.+)[\]>]$/.exec(source.trim())?.[1] ?? list[1].replace(/s$/, ''); return { type: 'array', items: typeSchema(inner) } }
  const size = /\((\d+)(?:,(\d+))?\)/.exec(text)
  const base = ((): Schema => {
    if (!text) return {}
    if (/^(?:list|array)$/.test(text)) return { type: 'array' }
    if (/^file/.test(text)) return { type: 'string', format: 'binary' }
    if (/^bool/.test(text)) return { type: 'boolean' }
    if (/^object/.test(text)) return { type: 'object' }
    if (/uuid|guid/.test(text)) return { type: 'string', format: 'uuid' }
    if (/date-?time/.test(text)) return { type: 'string', format: 'date-time' }
    if (/^(?:string\()?date\)?$/.test(text)) return { type: 'string', format: 'date' }
    if (/^(?:int|long)/.test(text)) return { type: 'integer', ...(/64|long/.test(text) ? { format: 'int64' } : /32/.test(text) ? { format: 'int32' } : {}) }
    if (/^(?:decimal|number|double|float)/.test(text)) return { type: 'number' }
    if (/^string/.test(text)) return { type: 'string', ...(size ? (size[2] ? { minLength: Number(size[1]), maxLength: Number(size[2]) } : { maxLength: Number(size[1]) }) : {}) }
    return { type: 'string' }
  })()
  if (text && compact(typeText(base)) !== text) {
    // Pure spelling differences (Datetime, int64 written three ways) are normalised; real detail is kept.
    const same = /^(?:integer\((?:int)?(?:32|64)\)|integer\(int(?:32|64)\)|long|(?:string\()?date-?time\)?|string\((?:uuid|guid)\)|uuid|guid|array|arrayofobjects)$/.test(text)
    if (!same) base['x-data-type'] = pretty(source)
  }
  return base
}
export function typeText(schema: Schema): string {
  if (schema['x-data-type']) return pretty(schema['x-data-type'])
  switch (schema.type) {
    case 'integer': return schema.format ? `Integer (${schema.format})` : 'Integer'
    case 'number': return 'Decimal'
    case 'array': return schema.items && schema.items.type !== 'object' && !schema.items.properties && schema.items.type ? `List [${typeText(schema.items)}]` : 'List'
    case 'string': return schema.format === 'uuid' ? 'String (UUID)' : schema.format === 'date-time' ? 'DateTime' : schema.format === 'date' ? 'Date' : schema.format === 'binary' ? 'File'
      : schema.maxLength !== undefined ? `String (${schema.minLength !== undefined ? `${schema.minLength}–` : ''}${schema.maxLength})` : 'String'
    case 'boolean': return 'Boolean'
    default: return schema.type === 'object' || schema.properties ? 'Object' : schema.type ?? ''
  }
}

// Fills enum, limits and default from the "Allowed Value" text; whatever cannot be expressed stays as written.
export function applyAllowed(schema: Schema, source: string): Schema {
  const text = source.trim()
  if (!text) return schema
  const numeric = schema.type === 'integer' || schema.type === 'number'
  const range = /^(-?\d+)\s*[-–]\s*(-?\d+)$/.exec(text)
  if (numeric && range) return { ...schema, minimum: Number(range[1]), maximum: Number(range[2]) }
  const bounds = /^greater than (-?[\d.]+)(?: and less than (-?[\d.]+))?$/i.exec(text)
  if (numeric && bounds) return { ...schema, minimum: Number(bounds[1]), exclusiveMinimum: true, ...(bounds[2] ? { maximum: Number(bounds[2]), exclusiveMaximum: true } : {}) }
  if (schema.type === 'string' && !schema.format) {
    let fallback: string | undefined
    const tokens = text.split(/[,\n]+/).map((token) => {
      const plain = token.replace(/["“”]/g, '').replace(/\(default\)/i, () => { fallback = ''; return '' }).trim()
      if (fallback === '') fallback = plain
      return plain
    }).filter(Boolean)
    const names = tokens.every((token) => /^[A-Za-z][\w-]*$/.test(token)) && !/^[yMdHhms]+$/i.test(text) && !/^string$/i.test(text) && !/^ex\b/i.test(text)
    if (names) return { ...schema, enum: [...new Set(tokens)], ...(fallback ? { default: fallback } : {}) }
  }
  return { ...schema, 'x-allowed-values': text.replace(/\s+/g, ' ') }
}
export function allowedText(schema: Schema): string {
  if (schema['x-allowed-values']) return schema['x-allowed-values']
  if (schema.enum) return schema.enum.map((value) => `${value}${value === schema.default ? ' (default)' : ''}`).join(', ')
  if (schema.exclusiveMinimum && schema.minimum !== undefined) return `Greater than ${schema.minimum}${schema.exclusiveMaximum && schema.maximum !== undefined ? ` and less than ${schema.maximum}` : ''}`
  if (schema.minimum !== undefined && schema.maximum !== undefined) return `${schema.minimum}–${schema.maximum}`
  return schema.minimum !== undefined ? `Min: ${schema.minimum}` : schema.maximum !== undefined ? `Max: ${schema.maximum}` : ''
}
export const isRequired = (usage: string) => /^(?:r|m|yes|required|mandatory)$/i.test(usage.trim())
export const usageDetail = (usage: string) => (usage && !/^(?:r|m|o|yes|no|required|mandatory|optional)$/i.test(usage.trim()) ? { 'x-usage': usage.trim().replace(/\s+/g, ' ') } : {})
export const rowSchema = (row: Row): Schema => {
  const { 'x-data-type': dataType, ...schema } = applyAllowed(typeSchema(row.type), row.allowed)
  return { ...schema, ...(row.description ? { description: row.description } : {}), ...(dataType ? { 'x-data-type': dataType } : {}), ...usageDetail(row.usage) }
}

interface Node { name: string; row?: Row; item?: Row; array: boolean; children: Map<string, Node> }
export function rowsToSchema(rows: Row[], report: (message: string) => void): Schema {
  const root: Node = { name: '', array: false, children: new Map() }
  for (const row of rows) {
    const segments = row.name.split('/').filter(Boolean).filter((segment, index, all) => !(all[index + 1] && all[index + 1].replace(/\[\w*\]$/, '') === segment && all[index + 1] !== segment))
    let node = root, item = false
    for (const segment of segments) {
      const name = segment.replace(/\[\w*\]$/, '')
      item = name !== segment
      let next = node.children.get(name.toLowerCase())
      if (!next) node.children.set(name.toLowerCase(), next = { name, array: false, children: new Map() })
      else if (next.name !== name) report(`"${next.name}" is also written "${name}"; "${next.name}" was used, check it against the real API.`)
      if (item) next.array = true
      node = next
    }
    if (node === root) continue
    if (item) node.item = row
    else if (node.row) report(`"${row.name}" is listed twice; the first one was used.`)
    else node.row = row
  }
  const object = (node: Node, base: Schema): Schema => {
    const children = [...node.children.values()], required = children.filter((child) => isRequired(child.row?.usage ?? '')).map((child) => child.name)
    return { ...base, type: 'object', ...(required.length ? { required } : {}), properties: Object.fromEntries(children.map((child) => [child.name, build(child)])) }
  }
  const build = (node: Node): Schema => {
    const own = node.row ? rowSchema(node.row) : {}
    if (node.array || own.type === 'array') {
      // The card has a row for the list item itself ("items[i]"): its usage marks that the row is wanted again.
      const item = node.item ? { ...rowSchema(node.item), 'x-usage': node.item.usage || 'O' } : own.items ?? {}
      return { ...own, type: 'array', items: node.children.size ? object(node, item) : Object.keys(item).length ? item : { type: 'object' } }
    }
    return node.children.size ? object(node, own) : own
  }
  return object(root, {})
}

export function schemaToRows(schema: Schema, resolve: (schema: Schema) => Schema, prefix = '', parents: Schema[] = []): Row[] {
  const target = resolve(schema), whole = merged(target, resolve), path = [...parents, target]
  // A schema that contains itself is written out once.
  if (parents.includes(target)) return []
  if (whole.type === 'array' && !prefix) return schemaToRows(whole.items ?? {}, resolve, '[i]/', path)
  return Object.entries(whole.properties ?? {}).flatMap(([name, value]) => {
    const property = merged(resolve(value), resolve), item = property.type === 'array' ? merged(resolve(property.items ?? {}), resolve) : undefined
    const row: Row = { name: prefix + name, type: typeText(item ? { ...property, items: item } : property), allowed: allowedText(property), usage: property['x-usage'] ?? (whole.required?.includes(name) ? 'R' : 'O'), description: property.description ?? '' }
    const itemRow: Row[] = item && (item.description || item['x-usage']) ? [{ name: `${prefix}${name}[i]`, type: typeText(item), allowed: allowedText(item), usage: item['x-usage'] ?? 'O', description: item.description ?? '' }] : []
    return [row, ...itemRow, ...(item ? schemaToRows(item, resolve, `${prefix}${name}[i]/`, path) : property.properties ? schemaToRows(property, resolve, `${prefix}${name}/`, path) : [])]
  })
}
const merged = (schema: Schema, resolve: (schema: Schema) => Schema): Schema => (schema.allOf ?? []).map(resolve).reduce<Schema>((all, part) => ({ ...all, ...part, properties: { ...all.properties, ...part.properties }, required: [...(all.required ?? []), ...(part.required ?? [])] }), schema)

export function inferSchema(value: unknown): Schema {
  if (Array.isArray(value)) return { type: 'array', items: value.length ? inferSchema(value[0]) : { type: 'object' } }
  if (value instanceof Num) return { type: 'number' }
  if (value && typeof value === 'object') return { type: 'object', properties: Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, inferSchema(entry)])) }
  return { type: typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'boolean' : 'string' }
}
