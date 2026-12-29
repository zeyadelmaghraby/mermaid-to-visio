// API cards <-> OpenAPI 3.0.3 YAML. Card details that OpenAPI has no place for travel in x- fields, so Word can be rebuilt.
import { isPair, isScalar, LineCounter, parseDocument, stringify, visit } from 'yaml'
import { plainText } from '../wordyaml/inline'
import { readYaml, writeYaml, type Block, type WordDocument } from '../wordyaml/model'
import { cellText, emptyCard, readCards, type Card, type Row } from './cards'
import { drawApiDocument } from './design'
import { formatJson, formatSample, layoutSample, Num, numberFromSource, numberNode, readSample, STATUS } from './sample'
import { allowedText, inferSchema, isRequired, pretty as prettyType, rowSchema, rowsToSchema, schemaToRows, typeText, type Schema } from './schema'

type Json = Record<string, unknown>
interface Parameter { $ref?: string; name: string; in: string; required?: boolean; description?: string; schema?: Schema; 'x-usage'?: string }
interface Media { schema?: Schema & { $ref?: string }; example?: unknown }
interface Response { $ref?: string; description: string; headers?: Record<string, { schema?: Schema; example?: unknown }>; content?: Record<string, Media>; 'x-error-codes'?: { code: string; message: string }[]; 'x-sample'?: string }
interface Operation extends Json {
  operationId?: string; summary?: string; description?: string; tags?: string[]; parameters?: Parameter[]; requestBody?: { required?: boolean; content?: Record<string, Media> }
  responses?: Record<string, Response>; security?: unknown[]; servers?: { url: string }[]
}
const METHODS = ['get', 'post', 'put', 'patch', 'delete', 'head', 'options']
const JSON_TYPE = 'application/json'
const compactObject = <Value extends object>(value: Value) => Object.fromEntries(Object.entries(value).filter(([, entry]) => entry !== undefined && entry !== '' && !(Array.isArray(entry) && !entry.length))) as Value

const errorStatus = (code: string) => { const digits = /(\d{6})\s*$/.exec(code)?.[1] ?? ''; return [digits.slice(0, 3), digits.slice(3)].find((part) => part in STATUS || /^[45]0\d$/.test(part)) }

function camel(text: string) {
  const words = text.replace(/[^A-Za-z0-9]+/g, ' ').trim().split(/\s+/).filter(Boolean)
  return words.map((word, index) => (index ? word[0].toUpperCase() + word.slice(1) : word[0].toLowerCase() + word.slice(1))).join('') || 'operation'
}
function splitUrl(url: string): { server?: string; path: string } {
  const match = /^(?:(https?:\/\/)?\[?\{?([\w.:-]+)\}?\]?)?(\/[^?]*)/.exec(url)
  return { server: match?.[2], path: match?.[3] ?? `/${url.split('?')[0]}` }
}

export function cardsToOpenApi(word: WordDocument): { yaml: string; notices: string[]; count: number } {
  const { cards, frontMatter, appendix } = readCards(word), notices: string[] = []
  const paths: Record<string, Record<string, Operation>> = {}, duplicates: Json[] = [], order: string[] = [], ids = new Set<string>()
  const servers = cards.map((card) => splitUrl(card.url).server).filter((server): server is string => Boolean(server))
  const main = [...new Set(servers)].sort((left, right) => servers.filter((entry) => entry === right).length - servers.filter((entry) => entry === left).length)[0] ?? 'BaseURL'
  const server = (name: string) => (name.includes('.') || name.includes(':') ? { url: `https://${name}` } : { url: `https://{${name}}`, variables: { [name]: { default: 'api.example.com' } } })
  let errorSchema: Schema | undefined, bearer: string | undefined

  for (const card of cards) {
    const title = card.heading || card.name, note = (message: string) => { if (!notices.includes(`${title}: ${message}`)) notices.push(`${title}: ${message}`) }
    if (!card.method) note(`the end point "${card.url}" has no HTTP method; GET was used.`)
    const location = splitUrl(card.url), signature = (path: string) => path.replace(/\{[^}]*\}/g, '{}').toLowerCase()
    const path = Object.keys(paths).find((known) => signature(known) === signature(location.path)) ?? location.path
    if (/[^/]\{/.test(path)) note(`a "/" seems to be missing before "{" in ${path}.`)
    const method = card.method || 'get', variables = [...path.matchAll(/\{([^}]+)\}/g)].map((match) => match[1])

    const parameters: Parameter[] = [], add = (place: string, row: Row, name = row.name) => {
      const { description, 'x-usage': usage, ...schema } = rowSchema(row)
      parameters.push(compactObject({ name, in: place, required: place === 'path' || isRequired(row.usage) || undefined, description, 'x-usage': place === 'path' ? undefined : usage, schema: Object.keys(schema).length ? schema : { type: 'string' } }))
    }
    for (const row of card.headers) {
      if (/^authorization$/i.test(row.name)) { bearer ??= row.description; continue }
      if (/^(?:accept|content-type)$/i.test(row.name)) continue
      // Header cards have no type column: "string(UUID)" stands under Allowed Values.
      add('header', !row.type && /^(?:string|integer|decimal|boolean|uuid|date)/i.test(row.allowed) ? { ...row, type: row.allowed, allowed: '' } : { ...row, type: row.type || 'string' })
    }
    const declared = new Set<string>()
    for (const row of card.path) {
      const name = variables.find((variable) => variable.toLowerCase() === row.name.toLowerCase()) ?? (card.path.length === 1 && variables.length === 1 ? variables[0] : undefined)
      if (!name) { note(`path variable "${row.name}" is not part of ${path}; it was left out.`); continue }
      declared.add(name); add('path', row, name)
    }
    for (const name of variables) if (!declared.has(name)) { note(`path variable "${name}" is not described in the card.`); add('path', { name, type: 'string', allowed: '', usage: 'R', description: '' }) }
    for (const row of card.query) if (!parameters.some((entry) => entry.in === 'query' && entry.name === row.name)) add('query', row)

    // ---- request body
    let requestBody: Operation['requestBody'], sampleRequest: string | undefined = card.sampleRequest ? formatSample(card.sampleRequest) : undefined
    if (card.body.length) {
      const media: Media = { schema: rowsToSchema(card.body, note) }
      if (card.sampleRequest) {
        const sample = readSample(card.sampleRequest)
        if (sample.repaired) note(REPAIRED('sample request'))
        if (sample.json !== undefined) { media.example = sample.json; if (!sample.head.length) sampleRequest = undefined } else if (sample.broken) note(`the sample request is not valid JSON (${sample.broken}); it was kept as text.`)
      }
      requestBody = { required: true, content: { [JSON_TYPE]: media } }
    }

    // ---- responses
    const responses: Record<string, Response> = {}, success = readSample(card.sampleSuccess), code = success.status ?? '200'
    const contentType = card.responseHeaders.find(([name]) => /^content-type$/i.test(name))?.[1].split(';')[0].trim() || JSON_TYPE
    const headers = Object.fromEntries(card.responseHeaders.filter(([name]) => !/^content-type$/i.test(name)).map(([name, value]) => [name, { schema: { type: 'string' }, example: value }]))
    const media: Media = {}
    if (!/json/i.test(contentType)) {
      const file = card.response[0]
      media.schema = compactObject({ type: 'string', format: 'binary', title: file?.name, description: file?.description, 'x-data-type': file && file.type.toLowerCase() !== 'file' ? prettyType(file.type) : undefined })
      if (card.response.length > 1) note('only the first response element of a file download was kept.')
    } else if (card.response.length) media.schema = rowsToSchema(card.response, note)
    if (success.repaired) note(REPAIRED('sample success response'))
    if (success.json !== undefined) media.example = success.json
    else if (success.broken) note(`the sample success response is not valid JSON (${success.broken}); it was kept as text.`)
    responses[code] = compactObject({ description: STATUS[code] ?? 'Success', headers: Object.keys(headers).length ? headers : undefined, content: Object.keys(media).length ? { [contentType]: media } : undefined, 'x-sample': card.sampleSuccess && success.json === undefined ? layoutSample(success.head, success.rest) : undefined })
    for (const error of card.errors) {
      const status = errorStatus(error.code) ?? (error.status || 'default')
      const response = responses[status] ??= { description: STATUS[status] ?? 'Error', 'x-error-codes': [] }
      if (!response['x-error-codes']?.some((known) => known.code === error.code && known.message === error.message)) (response['x-error-codes'] ??= []).push({ code: error.code, message: error.message })
    }
    for (const text of card.sampleErrors) {
      const sample = readSample(text), reported = /"code"\s*:\s*"([^"]+)"/.exec(text)?.[1] ?? '', status = errorStatus(reported) ?? sample.status ?? 'default'
      const response = responses[status] ??= { description: STATUS[status] ?? 'Error' }
      if (sample.repaired) note(REPAIRED('sample error response'))
      if (sample.json !== undefined && !response.content) { const inferred = inferSchema(sample.json)
        // The most complete error sample describes the error format.
        if (!errorSchema || JSON.stringify(inferred).length > JSON.stringify(errorSchema).length) errorSchema = inferred
        response.content = { [JSON_TYPE]: { example: sample.json } } }
      else if (sample.json === undefined) { response['x-sample'] = [response['x-sample'], text].filter(Boolean).join('\n\n'); note(`a sample error response is not valid JSON (${sample.broken ?? 'no JSON found'}); it was kept as text.`) }
    }

    let operationId = camel(card.name || title)
    for (let index = 2; ids.has(operationId); index++) operationId = `${camel(card.name || title)}${index}`
    ids.add(operationId); order.push(operationId)
    const segments = path.split('/').filter((segment) => segment && !segment.startsWith('{')), version = segments.findIndex((segment) => /^v\d+$/i.test(segment))
    const operation: Operation = compactObject({
      tags: [(segments[version + 1] ?? segments[0] ?? 'api').replace(/\{.*$/, '')], summary: card.name || title, description: card.description, operationId,
      'x-heading': title !== card.name && title !== `${card.name} API` ? title : undefined, 'x-sprint': card.sprint, 'x-user-story': card.userStory, 'x-user-type': card.userType, 'x-notes': card.notes,
      servers: location.server && location.server !== main ? [server(location.server)] : undefined,
      security: card.headers.some((row) => /^authorization$/i.test(row.name)) ? [{ bearerAuth: [] }] : undefined,
      parameters, requestBody, 'x-sample-request': sampleRequest,
      responses: Object.fromEntries(Object.entries(responses).sort(([left], [right]) => left.localeCompare(right))),
    })
    if (paths[path]?.[method]) { duplicates.push({ path, method, ...operation }); note(`${method.toUpperCase()} ${path} is already used by "${paths[path][method].summary}". OpenAPI allows it once, so this card is under x-duplicate-operations.`) } else (paths[path] ??= {})[method] = operation
  }

  // ---- shared parts are written once
  const operations = [...Object.values(paths).flatMap((item) => Object.values(item)), ...(duplicates as Operation[])], components: Record<string, Json> = {}
  if (bearer !== undefined) components.securitySchemes = { bearerAuth: compactObject({ type: 'http', scheme: 'bearer', description: bearer }) }
  const share = <Value extends object>(kind: string, values: Value[], nameOf: (value: Value) => string, numbered: boolean) => {
    const uses = new Map<string, Value[]>()
    for (const value of values) {
      // Two texts that differ only in line breaks are the same.
      const key = JSON.stringify(value).replace(/(?:\\n|\s)+/g, ' ')
      uses.set(key, [...(uses.get(key) ?? []), value])
    }
    for (const [, same] of [...uses].filter(([, list]) => list.length > 1).sort((left, right) => right[1].length - left[1].length)) {
      const part = (components[kind] ??= {}), base = nameOf(same[0])
      // Parameters share only their most common form; the rest is easier to read in place.
      if (base in part && !numbered) continue
      let name = base
      for (let index = 2; name in part; index++) name = `${base}${index}`
      part[name] = { ...same[0] }
      for (const value of same) { for (const key of Object.keys(value)) delete (value as Json)[key]; (value as Json).$ref = `#/components/${kind}/${name}` }
    }
  }
  if (errorSchema) {
    components.schemas = { ErrorResponse: errorSchema }
    for (const operation of operations) for (const [status, response] of Object.entries(operation.responses ?? {})) if (/^[45]|default/.test(status)) response.content = { [JSON_TYPE]: { schema: { $ref: '#/components/schemas/ErrorResponse' }, ...response.content?.[JSON_TYPE] } }
  }
  share('parameters', operations.flatMap((operation) => operation.parameters ?? []).filter((parameter) => parameter.in !== 'path'), (parameter) => parameter.name.replace(/[^\w.-]/g, ''), false)
  share('responses', operations.flatMap((operation) => Object.entries(operation.responses ?? {}).filter(([status]) => /^[45]/.test(status)).map(([, response]) => response)), (response) => response.description.replace(/[^\w]/g, ''), true)

  const tagNames = [...new Set(operations.flatMap((operation) => operation.tags ?? []))]
  for (const operation of operations) {
    const tag = operation.tags?.[0] ?? '', likely = tagNames.find((name) => name.length > 4 && tag === `${name}${tag.slice(-1)}`)
    if (likely) notices.push(`${operation.summary}: "${tag}" in the end point looks like a typing mistake for "${likely}".`)
  }

  const changeLog = frontMatter.flatMap((block) => {
    if (block.kind !== 'table' || block.rows.length < 2 || !block.rows[0].some((cell) => /^date$/i.test(cellText(cell)))) return []
    const names = block.rows[0].map((cell) => camel(cellText(cell)))
    return block.rows.slice(1).map((row) => Object.fromEntries(row.map((cell, index) => [names[index] ?? `column${index + 1}`, cellText(cell)])))
  })
  const lost = frontMatter.filter((block) => block.kind === 'image' || (block.kind === 'paragraph' && block.style?.toLowerCase() !== 'title' && !/^change (?:tracker|log|history)$/i.test(tidyText(block.text))))
  if (lost.length) notices.push(`Cover: ${lost.length} text or picture block(s) before the first heading have no place in OpenAPI and were left out.`)
  const fields = Object.fromEntries(Object.entries(word.fields).filter(([name]) => !/^version$/i.test(name)))
  const document = compactObject({
    openapi: '3.0.3', info: compactObject({ title: word.title || 'API', version: Object.entries(word.fields).find(([name]) => /^version$/i.test(name))?.[1] ?? '1.0.0' }),
    'x-fields': Object.keys(fields).length ? fields : undefined, 'x-change-log': changeLog,
    servers: [server(main)], tags: tagNames.map((name) => ({ name })),
    paths, 'x-duplicate-operations': duplicates, components: Object.keys(components).length ? components : undefined, 'x-card-order': order,
    'x-appendix': appendix.length ? plainBlocks(appendix) : undefined,
  })
  return { yaml: stringify(document, (_: unknown, value: unknown) => (value instanceof Num ? numberNode(value) : value), { lineWidth: 0, aliasDuplicateObjects: false }), notices, count: cards.length }
}
const REPAIRED = (what: string) => `the ${what} had a missing comma or bracket; it was corrected.`
const tidyText = (text: string) => plainText(text).trim()

// Text outside the cards keeps the document format, without the colours of the old layout.
function plainBlocks(blocks: Block[]): unknown {
  const clean = (list: Block[]): Block[] => list.map((block) => {
    if (block.kind !== 'table') return 'text' in block ? { ...block, text: block.text.replace(/<\/?(?:color|mark)(?:=[^>]*)?>/g, '') } : block
    return { ...block, style: undefined, rows: block.rows.map((row) => row.map((cell) => {
      const { shade: _shade, ...rest } = cell, text = cellText(cell)
      void _shade
      return /[{}]/.test(text) && text.includes('\n') ? { ...rest, text: undefined, content: [{ kind: 'code' as const, text }] } : rest.content ? { ...rest, content: clean(rest.content) } : { ...rest, text: (rest.text ?? '').replace(/<\/?(?:color|mark)(?:=[^>]*)?>/g, '') }
    })) }
  })
  return parseDocument(writeYaml({ title: '', fields: {}, frontMatter: [], content: clean(blocks), images: new Map() })).toJS().content
}

// ----------------------------------------------------------- OpenAPI -> Word
export const isOpenApi = (source: string) => /^\s*["']?(?:openapi|swagger)["']?\s*:/m.test(source.slice(0, 20_000)) && !/^format:\s*word-yaml/m.test(source.slice(0, 5000))

export function openApiToWord(source: string): WordDocument & { apiCount: number } {
  const lines = new LineCounter(), parsed = parseDocument(source.replace(/^\uFEFF/, ''), { lineCounter: lines, prettyErrors: false })
  if (parsed.errors.length) throw new Error(parsed.errors.slice(0, 5).map((error) => `Line ${lines.linePos(error.pos[0]).line}: ${error.message}`).join('\n'))
  // Samples keep the spelling of their numbers (50.0, 250.50).
  visit(parsed, { Scalar(key, node, path) {
    const exact = key !== 'key' && typeof node.value === 'number' && path.some((parent) => isPair(parent) && isScalar(parent.key) && /^(?:example|value)$/.test(String(parent.key.value))) ? numberFromSource(node.source) : undefined
    if (exact instanceof Num) node.value = exact
  } })
  const root = parsed.toJS() as Json & { info?: { title?: string; version?: unknown }; paths?: Record<string, Json>; servers?: { url: string }[] }
  if (!/^3\./.test(String(root.openapi ?? ''))) throw new Error('Only OpenAPI 3 files can be converted. Swagger 2 files can be upgraded in the Swagger Editor (Edit → Convert to OpenAPI 3).')
  if (!root.paths || typeof root.paths !== 'object') throw new Error('The OpenAPI file needs a "paths:" section.')
  const resolve = <Value,>(value: Value): Value => {
    let current: unknown = value
    for (let step = 0; step < 20; step++) {
      const reference = (current as { $ref?: unknown } | undefined)?.$ref
      if (typeof reference !== 'string') return current as Value
      const target = reference.startsWith('#/') ? reference.slice(2).split('/').reduce<unknown>((node, key) => (node as Json | undefined)?.[key.replace(/~1/g, '/').replace(/~0/g, '~')], root) : undefined
      if (target === undefined) throw new Error(`The reference ${reference} points to nothing in this file.`)
      current = target
    }
    throw new Error('The file has references that point to each other in a circle.')
  }
  const text = (value: unknown) => (value === undefined || value === null ? '' : String(value))
  const pretty = (value: unknown) => (typeof value === 'string' ? value : formatJson(value))
  const media = (content: Record<string, Media> | undefined) => { const [type, value] = Object.entries(content ?? {})[0] ?? []; return { type, value } }
  const exampleOf = (value: (Media & { examples?: Record<string, { value?: unknown }> }) | undefined) => value?.example ?? resolve(Object.values(value?.examples ?? {})[0])?.value

  const toCard = (path: string, method: string, shared: Parameter[], operation: Operation): Card => {
    const name = text(operation.summary || operation.operationId) || `${method.toUpperCase()} ${path}`
    const card = emptyCard(text(operation['x-heading']) || (/\bAPI\b/i.test(name) ? name : `${name} API`)), base = (operation.servers?.[0] ?? root.servers?.[0])?.url ?? ''
    Object.assign(card, { name, description: text(operation.description), method, url: `${base.replace(/\/$/, '').replace(/\{([^}]+)\}/g, '[$1]')}${path}`, sprint: text(operation['x-sprint']), userStory: text(operation['x-user-story']), userType: text(operation['x-user-type']), notes: ((operation['x-notes'] as unknown[]) ?? []).map(text) })
    const own = (operation.parameters ?? []).map(resolve), all = [...shared.map(resolve).filter((entry) => !own.some((other) => other.name === entry.name && other.in === entry.in)), ...own]
    for (const parameter of all) {
      const schema = resolve(parameter.schema ?? {}), row: Row = { name: parameter.name, type: typeText(schema.type === 'array' ? { ...schema, items: resolve(schema.items ?? {}) } : schema), allowed: allowedText(schema), usage: parameter['x-usage'] ?? (parameter.required ? 'R' : 'O'), description: parameter.description ?? '' }
      if (parameter.in === 'header') card.headers.push({ ...row, allowed: row.allowed || row.type })
      else if (parameter.in === 'path') card.path.push(row)
      else if (parameter.in === 'query') card.query.push(row)
    }
    const security = operation.security ?? (root.security as unknown[] | undefined), schemes = (root.components as { securitySchemes?: Record<string, { type?: string; scheme?: string; description?: string }> } | undefined)?.securitySchemes ?? {}
    for (const key of Object.keys((security?.[0] ?? {}) as Json)) if (schemes[key]?.type === 'http' || schemes[key]?.type === 'oauth2') card.headers.splice(card.headers.findIndex((row) => /^idempotency/i.test(row.name)) >>> 0, 0, { name: 'Authorization', type: '', allowed: schemes[key].scheme === 'basic' ? 'Basic credentials' : 'Bearer token', usage: 'R', description: schemes[key].description ?? '' })
    const body = media(resolve(operation.requestBody)?.content), bodyExample = exampleOf(body.value)
    if (body.value?.schema) card.body = schemaToRows(body.value.schema, resolve)
    card.sampleRequest = operation['x-sample-request'] ? formatSample(text(operation['x-sample-request'])) : (bodyExample === undefined ? '' : pretty(bodyExample))
    for (const [status, value] of Object.entries(operation.responses ?? {})) {
      const response = resolve(value), content = media(response.content), example = exampleOf(content.value), type = content.type ?? JSON_TYPE
      const first = `HTTP/1.1 ${/^\d/.test(status) ? status : '500'} ${STATUS[status] ?? ''}`.trim(), head = [first, `Content-Type: ${type}${type === JSON_TYPE && /^[23]/.test(status) ? '; charset=UTF-8' : ''}`]
      const sample = [response['x-sample'] ? formatSample(text(response['x-sample']), head) : '', example === undefined ? '' : layoutSample(head, pretty(example))].filter(Boolean)
      if (/^[23]/.test(status)) {
        const schema = resolve(content.value?.schema ?? {})
        if (!card.responseHeaders.length) card.responseHeaders = [...(content.type ? [['Content-Type', type === JSON_TYPE ? `${JSON_TYPE}; charset=UTF-8` : type] as [string, string]] : []), ...Object.entries(response.headers ?? {}).map(([header, entry]): [string, string] => [header, text(resolve(entry).example) || typeText(resolve(resolve(entry).schema ?? {}))])]
        if (!card.response.length) card.response = schema.format === 'binary' ? [{ name: schema.title ?? 'File', type: typeText(schema), allowed: '', usage: 'R', description: schema.description ?? '' }] : schemaToRows(schema, resolve)
        if (sample.length && !card.sampleSuccess) card.sampleSuccess = sample.join('\n\n')
      } else {
        card.errors.push(...(response['x-error-codes'] ?? [{ code: status, message: text(response.description) }]).map((error) => ({ code: text(error.code), message: text(error.message), status: /^\d/.test(status) ? status : '' })))
        card.sampleErrors.push(...sample)
      }
    }
    return card
  }

  const entries = Object.entries(root.paths).flatMap(([path, item]) => METHODS.filter((method) => item?.[method]).map((method) => ({ operation: item[method] as Operation, card: toCard(path, method, (item.parameters as Parameter[]) ?? [], item[method] as Operation) })))
  for (const { path, method, ...operation } of (root['x-duplicate-operations'] as (Operation & { path: string; method: string })[]) ?? []) entries.push({ operation, card: toCard(path, method, [], operation) })
  if (!entries.length) throw new Error('The OpenAPI file has no operations under "paths:".')
  const order = (root['x-card-order'] as string[]) ?? [], position = (operation: Operation) => { const at = order.indexOf(operation.operationId ?? ''); return at < 0 ? order.length : at }
  entries.sort((left, right) => position(left.operation) - position(right.operation))

  const log = (root['x-change-log'] as Json[]) ?? [], names = [...new Set(log.flatMap((entry) => Object.keys(entry)))]
  const count = entries.length, title = text(root.info?.title), last = log.map((entry) => text(entry.date)).filter(Boolean).pop()
  const label = (name: string) => name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/^./, (first) => first.toUpperCase())
  const appendix = root['x-appendix'] ? readYaml(stringify({ content: root['x-appendix'] }, { lineWidth: 0, aliasDuplicateObjects: false })).content : []
  const fields = Object.fromEntries(Object.entries((root['x-fields'] as Json) ?? {}).map(([key, value]) => [key, text(value)]))
  const subject = title.replace(/\s*API(?:\s+Definition(?:\s+Cards?)?)?\s*$/i, '').trim() || title
  return {
    title, fields: { ...fields, Version: text(root.info?.version) }, frontMatter: [], images: new Map(), apiCount: count,
    content: drawApiDocument({ cards: entries.map((entry) => entry.card), changeLog: log.map((entry) => names.map((name) => text(entry[name]))), changeColumns: names.map(label), appendix }),
    cover: { module: subject, text: `API specification for the ${subject} module, generated from the OpenAPI definition.`, rows: [['Last change', last ?? ''], ['APIs', String(count)], ['OpenAPI', text(root.openapi)]] },
  }
}
