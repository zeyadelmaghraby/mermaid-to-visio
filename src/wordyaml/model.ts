import { Document, LineCounter, isAlias, isMap, isScalar, isSeq, parseDocument, visit, type Node as YamlNode, type YAMLMap } from 'yaml'

export const FORMAT = 'word-yaml/1'
export type Align = 'left' | 'center' | 'right' | 'justify'
export type Direction = 'ltr' | 'rtl'
export const LIST_TYPES = ['bullet', 'number', 'outline', 'letter', 'upper-letter', 'roman', 'upper-roman'] as const
export type ListType = typeof LIST_TYPES[number]
export interface ListItem { text: string; type?: ListType; start?: number; list?: ListItem[] }
export interface Cell { text?: string; content?: Block[]; colspan?: number; rowspan?: number; align?: Align; shade?: string }
export type Block =
  | { kind: 'heading'; text: string; level: number; id?: string }
  | { kind: 'paragraph'; text: string; style?: string; align?: Align; dir?: Direction; id?: string }
  | { kind: 'list'; type: ListType; start?: number; items: ListItem[] }
  | { kind: 'table'; headerRows: number; style?: string; widths?: number[]; dir?: Direction; rows: Cell[][] }
  | { kind: 'image'; src: string; width?: number; height?: number; alt?: string; align?: Align }
  | { kind: 'code'; text: string }
  | { kind: 'toc'; value: string }
  | { kind: 'pageBreak' }
  | { kind: 'orientation'; value: 'portrait' | 'landscape' }
  | { kind: 'xml'; xml: string } // drawn by the API card layout; never read from or written to YAML
// What the cover shows besides the title.
export interface Cover { label?: string; module?: string; text?: string; rows: [string, string][] }
export interface WordDocument { title: string; fields: Record<string, string>; frontMatter: Block[]; content: Block[]; images: Map<string, Uint8Array>; cover?: Cover }

// ---------------------------------------------------------------- YAML out
const HELP = ` Edit the text below, then load this file in "YAML → Word".
 In any text: **bold**, *italic*, <u>underline</u>, [link](https://...). Write \\* for a plain asterisk.
 Blocks: heading + level, paragraph, list (type: bullet | number | outline | letter | roman),
 table (rows), image, code, toc, page_break, orientation (portrait | landscape).
 front_matter is everything before the first heading (cover, revision table); the Word layout has its own cover.`

const cm = (value: number) => `${Math.round(value * 100) / 100}cm`
const defined = (entry: Record<string, unknown>) => Object.fromEntries(Object.entries(entry).filter(([, value]) => value !== undefined))
const itemOut = (item: ListItem): unknown => item.list ? defined({ text: item.text, list: item.list.map(itemOut), type: item.type === 'bullet' ? undefined : item.type, start: item.start }) : item.text
const cellOut = (cell: Cell): unknown => {
  const { text, content, ...rest } = cell
  const extra = defined(rest)
  return !content && !Object.keys(extra).length ? text ?? '' : content ? { content: content.map(blockOut), ...extra } : { text: text ?? '', ...extra }
}
function blockOut(block: Block): unknown {
  switch (block.kind) {
    case 'heading': return defined({ heading: block.text, level: block.level, id: block.id })
    case 'paragraph': return defined({ paragraph: block.text, style: block.style, align: block.align, dir: block.dir, id: block.id })
    case 'list': return defined({ list: block.items.map(itemOut), type: block.type, start: block.start })
    case 'table': return defined({ table: block.rows.map((row) => row.map(cellOut)), header_rows: block.headerRows, widths: block.widths, style: block.style, dir: block.dir })
    case 'image': return defined({ image: block.src, width: block.width && cm(block.width), height: block.height && cm(block.height), alt: block.alt, align: block.align })
    case 'code': return { code: block.text }
    case 'toc': return { toc: block.value }
    case 'pageBreak': return { page_break: true }
    case 'orientation': return { orientation: block.value }
    case 'xml': return { page_break: true }
  }
}

export function toBase64(bytes: Uint8Array) {
  let binary = ''
  for (let index = 0; index < bytes.length; index += 0x8000) binary += String.fromCharCode(...bytes.subarray(index, index + 0x8000))
  return btoa(binary)
}

export function writeYaml(word: WordDocument, embedImages = false): string {
  const document = new Document({
    format: FORMAT, title: word.title,
    ...(Object.keys(word.fields).length ? { fields: word.fields } : {}),
    ...(word.frontMatter.length ? { front_matter: word.frontMatter.map(blockOut) } : {}),
    content: word.content.map(blockOut),
    ...(embedImages && word.images.size ? { images: Object.fromEntries([...word.images].map(([name, bytes]) => [name, toBase64(bytes)])) } : {}),
  }, { aliasDuplicateObjects: false })
  document.commentBefore = HELP
  // Short table rows and widths read best on one line.
  visit(document, { Seq(_, node, parent) {
    const texts = node.items.map((item) => (isScalar(item) ? String(item.value) : null))
    const numbers = node.items.length > 0 && node.items.every((item) => isScalar(item) && typeof item.value === 'number')
    const inTable = parent.length > 1 && isSeq(parent[parent.length - 1])
    if (numbers || (inTable && texts.every((text) => text !== null && !text.includes('\n')) && texts.join('').length <= 100)) node.flow = true
  } })
  return document.toString({ lineWidth: 0, flowCollectionPadding: false })
}

// ----------------------------------------------------------------- YAML in
class Reader {
  problems: string[] = []
  lines: LineCounter
  document: Document
  constructor(lines: LineCounter, document: Document) { this.lines = lines; this.document = document }

  fail(node: unknown, message: string) {
    const offset = (node as YamlNode | null)?.range?.[0]
    this.problems.push(`${offset === undefined ? '' : `Line ${this.lines.linePos(offset).line}: `}${message}`)
  }
  resolve(node: unknown): unknown { return isAlias(node) ? node.resolve(this.document as never) : node }
  text(node: unknown, what: string): string {
    const value = this.resolve(node)
    if (value === null || value === undefined) return ''
    if (isScalar(value)) return String(value.value ?? '').replace(/\r\n?/g, '\n')
    this.fail(node, `${what} must be text. If it contains ": " or starts with a symbol, put it in quotes.`)
    return ''
  }
  map(node: unknown, allowed: string[], what: string): Map<string, unknown> {
    const value = this.resolve(node), result = new Map<string, unknown>()
    if (!isMap(value)) { this.fail(node, `${what} must be a set of "key: value" lines.`); return result }
    for (const pair of (value as YAMLMap).items) {
      const key = isScalar(pair.key) ? String(pair.key.value) : ''
      if (allowed.length && !allowed.includes(key)) this.fail(pair.key, `"${key}" is not a known key of ${what}. Use: ${allowed.join(', ')}.`)
      else result.set(key, pair.value)
    }
    return result
  }
  list(node: unknown, what: string): unknown[] {
    const value = this.resolve(node)
    if (value === null || value === undefined || (isScalar(value) && !value.value)) return []
    if (isSeq(value)) return value.items
    this.fail(node, `${what} must be a list (lines that start with "- ").`)
    return []
  }
  optional<Value>(map: Map<string, unknown>, key: string, convert: (text: string) => Value | undefined, expected: string): Value | undefined {
    if (!map.has(key)) return undefined
    const text = this.text(map.get(key), key).trim()
    if (!text) return undefined
    const value = convert(text)
    if (value === undefined) this.fail(map.get(key), `${key} must be ${expected}, not "${text}".`)
    return value
  }
  choice<Value extends string>(map: Map<string, unknown>, key: string, choices: readonly Value[]) {
    return this.optional(map, key, (text) => choices.find((choice) => choice === text.toLowerCase()), choices.join(', '))
  }
  integer(map: Map<string, unknown>, key: string, minimum: number, maximum: number) {
    return this.optional(map, key, (text) => (/^\d+$/.test(text) && Number(text) >= minimum && Number(text) <= maximum ? Number(text) : undefined), `a whole number from ${minimum} to ${maximum}`)
  }

  items(node: unknown, depth = 0): ListItem[] {
    if (depth > 8) { this.fail(node, 'Lists can be nested at most 9 levels deep.'); return [] }
    return this.list(node, 'list').map((entry) => {
      if (!isMap(this.resolve(entry))) return { text: this.text(entry, 'A list item') }
      const map = this.map(entry, ['text', 'list', 'type', 'start'], 'a list item')
      const item: ListItem = { text: this.text(map.get('text'), 'text') }
      if (map.has('list')) {
        item.list = this.items(map.get('list'), depth + 1)
        item.type = this.choice(map, 'type', LIST_TYPES) ?? 'bullet'
        const start = this.integer(map, 'start', 0, 32767)
        if (start !== undefined) item.start = start
      }
      return item
    })
  }
  cell(node: unknown, depth: number): Cell {
    if (!isMap(this.resolve(node))) return { text: this.text(node, 'A table cell') }
    const map = this.map(node, ['text', 'content', 'colspan', 'rowspan', 'align', 'shade'], 'a table cell')
    const cell: Cell = map.has('content') ? { content: this.blocks(map.get('content'), depth + 1, 'content') } : { text: this.text(map.get('text'), 'text') }
    const colspan = this.integer(map, 'colspan', 1, 63), rowspan = this.integer(map, 'rowspan', 1, 32767)
    if (colspan && colspan > 1) cell.colspan = colspan
    if (rowspan && rowspan > 1) cell.rowspan = rowspan
    const align = this.align(map)
    if (align) cell.align = align
    const shade = this.optional(map, 'shade', (text) => /^#?([0-9a-f]{6})$/i.exec(text)?.[1].toUpperCase(), 'a colour such as D9E2F3')
    if (shade) cell.shade = shade
    return cell
  }
  align = (map: Map<string, unknown>) => this.choice(map, 'align', ['left', 'center', 'right', 'justify'] as const)
  dir = (map: Map<string, unknown>) => this.choice(map, 'dir', ['ltr', 'rtl'] as const)

  blocks(node: unknown, depth: number, what: string): Block[] {
    if (depth > 6) { this.fail(node, 'Tables are nested too deeply.'); return [] }
    return this.list(node, what).flatMap((entry) => this.block(entry, depth) ?? [])
  }
  block(node: unknown, depth: number): Block | undefined {
    const value = this.resolve(node)
    if (!isMap(value)) {
      const text = this.text(node, 'A block')
      return text === 'page_break' ? { kind: 'pageBreak' } : { kind: 'paragraph', text }
    }
    const kinds: Record<string, string[]> = {
      heading: ['level', 'id'], paragraph: ['style', 'align', 'dir', 'id'], list: ['type', 'start'], table: ['header_rows', 'widths', 'style', 'dir'],
      image: ['width', 'height', 'alt', 'align'], code: [], toc: [], page_break: [], orientation: [],
    }
    const keys = (value as YAMLMap).items.map((pair) => (isScalar(pair.key) ? String(pair.key.value) : ''))
    const kind = keys.find((key) => key in kinds)
    if (!kind) { this.fail(node, `This block starts with "${keys[0] ?? ''}", which is not a block type. Use: ${Object.keys(kinds).join(', ')}.`); return undefined }
    const map = this.map(node, [kind, ...kinds[kind]], `a ${kind} block`)
    const main = map.get(kind), id = map.has('id') ? this.text(map.get('id'), 'id') : undefined
    const clean = <Value extends Block>(block: Value) => defined(block as never) as unknown as Value
    switch (kind) {
      case 'heading': return clean({ kind, text: this.text(main, 'heading'), level: this.integer(map, 'level', 1, 9) ?? 1, id })
      case 'paragraph': return clean({ kind, text: this.text(main, 'paragraph'), style: map.has('style') ? this.text(map.get('style'), 'style') : undefined, align: this.align(map), dir: this.dir(map), id })
      case 'list': return clean({ kind, items: this.items(main), type: this.choice(map, 'type', LIST_TYPES) ?? 'bullet', start: this.integer(map, 'start', 0, 32767) })
      case 'table': {
        const rows = this.list(main, 'table').map((row) => this.list(row, 'Each table row').map((cell) => this.cell(cell, depth)))
        const widths = map.has('widths') ? this.list(map.get('widths'), 'widths').map((entry) => Number(this.text(entry, 'widths'))) : undefined
        if (widths?.some((width) => !(width > 0))) this.fail(map.get('widths'), 'widths must be positive numbers.')
        if (!rows.some((row) => row.length)) { this.fail(node, 'The table has no rows.'); return undefined }
        return clean({ kind, rows, headerRows: Math.min(this.integer(map, 'header_rows', 0, 100) ?? 1, rows.length), widths, dir: this.dir(map), style: map.has('style') ? this.text(map.get('style'), 'style') : undefined })
      }
      case 'image': {
        const size = (text: string) => { const match = /^(\d+(?:\.\d+)?)\s*(cm|mm|in|pt|px)?$/.exec(text); return match && Number(match[1]) > 0 ? Number(match[1]) * { cm: 1, mm: 0.1, in: 2.54, pt: 2.54 / 72, px: 2.54 / 96 }[match[2] ?? 'cm']! : undefined }
        return clean({ kind, src: this.text(main, 'image'), width: this.optional(map, 'width', size, 'a size such as 12cm'), height: this.optional(map, 'height', size, 'a size such as 8cm'), alt: map.has('alt') ? this.text(map.get('alt'), 'alt') : undefined, align: this.align(map) })
      }
      case 'code': return { kind, text: this.text(main, 'code').replace(/\n+$/, '') }
      case 'toc': {
        const text = this.text(main, 'toc').trim()
        return { kind, value: !text || text === 'true' ? '1-3' : text }
      }
      case 'orientation': {
        const orientation = this.choice(map, 'orientation', ['portrait', 'landscape'] as const)
        return orientation && { kind, value: orientation }
      }
      default: return this.text(main, kind) === 'false' ? undefined : { kind: 'pageBreak' }
    }
  }
}

export function readYaml(source: string): WordDocument {
  if (!source.trim()) throw new Error('The YAML is empty.')
  const lines = new LineCounter()
  // The failsafe schema keeps every value as typed: 1.10, 007 and "no" stay text.
  const document = parseDocument(source.replace(/^\uFEFF/, ''), { schema: 'failsafe', lineCounter: lines, prettyErrors: false })
  if (document.errors.length) {
    throw new Error(document.errors.slice(0, 5).map((error) => `Line ${lines.linePos(error.pos[0]).line}: ${error.message}${/tab/i.test(error.message) ? ' Indent with spaces, not tabs.' : ''}`).join('\n'))
  }
  const reader = new Reader(lines, document)
  const root = reader.map(document.contents, ['format', 'title', 'fields', 'front_matter', 'content', 'images'], 'the document')
  const format = root.has('format') ? reader.text(root.get('format'), 'format') : FORMAT
  if (format !== FORMAT) reader.fail(root.get('format'), `format must be ${FORMAT}.`)
  if (!root.has('content') && !reader.problems.length) reader.problems.push('The document needs a "content:" list.')
  const fields = Object.fromEntries([...(root.has('fields') ? reader.map(root.get('fields'), [], 'fields') : [])].map(([key, value]) => [key, reader.text(value, key)]))
  const images = new Map<string, Uint8Array>()
  for (const [name, value] of root.has('images') ? reader.map(root.get('images'), [], 'images') : []) {
    try { images.set(name, Uint8Array.from(atob(reader.text(value, name).replace(/\s/g, '')), (character) => character.charCodeAt(0))) } catch { reader.fail(value, `The embedded image ${name} is damaged.`) }
  }
  const word: WordDocument = { title: reader.text(root.get('title'), 'title'), fields, images,
    frontMatter: reader.blocks(root.get('front_matter'), 0, 'front_matter'), content: reader.blocks(root.get('content'), 0, 'content') }
  if (reader.problems.length) throw new Error(reader.problems.slice(0, 8).join('\n') + (reader.problems.length > 8 ? `\n... and ${reader.problems.length - 8} more problems.` : ''))
  return word
}

export function* eachBlock(blocks: Block[]): Generator<Block> {
  for (const block of blocks) {
    yield block
    if (block.kind === 'table') for (const cell of block.rows.flat()) if (cell.content) yield* eachBlock(cell.content)
  }
}
