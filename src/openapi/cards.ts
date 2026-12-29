// API definition cards: the tables of a Word API document <-> one plain record per API.
import { formatInline, plainText } from '../wordyaml/inline'
import type { Block, Cell, WordDocument } from '../wordyaml/model'

export interface Row { name: string; type: string; allowed: string; usage: string; description: string }
export interface Card {
  heading: string; name: string; description: string; method: string; url: string; sprint: string; userStory: string; userType: string
  headers: Row[]; path: Row[]; query: Row[]; body: Row[]; responseHeaders: [string, string][]; response: Row[]
  sampleRequest: string; sampleSuccess: string; sampleErrors: string[]; errors: { code: string; message: string }[]; notes: string[]
}
export interface CardDocument { cards: Card[]; frontMatter: Block[]; appendix: Block[] }
export const emptyCard = (heading: string): Card => ({ heading, name: '', description: '', method: '', url: '', sprint: '', userStory: '', userType: '', headers: [], path: [], query: [], body: [], responseHeaders: [], response: [], sampleRequest: '', sampleSuccess: '', sampleErrors: [], errors: [], notes: [] })

type Section = 'card' | 'headers' | 'path' | 'query' | 'body' | 'responseHeaders' | 'response' | 'sampleRequest' | 'sampleSuccess' | 'sampleErrors' | 'errors'
const SECTIONS: [RegExp, Section][] = [
  [/^api definition card$/, 'card'], [/^(?:http )?request headers?$/, 'headers'], [/^path (?:variables?|parameters?)$/, 'path'], [/^query (?:parameters?|variables?|strings?)$/, 'query'],
  [/^request (?:elements?|body|parameters?)$/, 'body'], [/^(?:http )?response headers?$/, 'responseHeaders'], [/^response (?:elements?|body|parameters?)$/, 'response'],
  [/^sample request(?: body)?$/, 'sampleRequest'], [/^sample (?:success(?:ful)? )?response$/, 'sampleSuccess'], [/^sample (?:\w+ )?error responses?$/, 'sampleErrors'], [/^(?:\w+ )?error codes?$/, 'errors'],
]
const sectionOf = (text: string) => { const plain = text.toLowerCase().replace(/[^a-z ]+/g, ' ').replace(/\s+/g, ' ').trim(); return SECTIONS.find(([pattern]) => pattern.test(plain))?.[1] }
const COLUMNS: [RegExp, keyof Row][] = [[/^(?:element|field|parameter|header)?(?: ?name)?$|^element$/, 'name'], [/type/, 'type'], [/allowed|value/, 'allowed'], [/usage|required|mandatory/, 'usage'], [/description|notes?/, 'description']]
const DEFAULTS: Record<string, (keyof Row)[]> = { headers: ['name', 'usage', 'allowed', 'description'], path: ['name', 'type', 'description'] }
const isHeaderRow = (cells: string[]) => /^(?:element|field|parameter|header)(?: name)?$|^name$/i.test(cells[0].trim())

export const tidy = (text: string) => text.replace(/\u00a0/g, ' ').split('\n').map((line) => line.trimEnd()).filter((line) => line.trim()).join('\n').trim()
export function cellText(cell: Cell): string {
  const lines = (blocks: Block[]): string => blocks.map((block) => {
    if ('text' in block) return block.kind === 'code' ? block.text : plainText(block.text)
    if (block.kind === 'list') { const items = (list: typeof block.items, indent: string): string[] => list.flatMap((item) => [`${indent}- ${plainText(item.text)}`, ...items(item.list ?? [], `${indent}  `)]); return items(block.items, '').join('\n') }
    return block.kind === 'table' ? block.rows.map((row) => row.map(cellText).join(' | ')).join('\n') : ''
  }).join('\n')
  return tidy(cell.content ? lines(cell.content) : plainText(cell.text ?? ''))
}
const dash = (text: string) => (/^[-–—]$/.test(text) ? '' : text)
const isCardTable = (block: Block) => block.kind === 'table' && block.rows.some((row) => row.length > 1 && /^end ?point$/i.test(cellText(row[0])))

export const hasCards = (word: WordDocument) => word.content.some(isCardTable)

export function readCards(word: WordDocument): CardDocument {
  const cards: Card[] = [], appendix: Block[] = []
  let heading: Block | null = null, card: Card | null = null, section: Section | undefined, columns: (keyof Row)[] | null = null
  const row = (cells: string[]) => {
    if (!card) return
    if (cells.length === 1 || cells.slice(1).every((cell) => !cell)) {
      const found = sectionOf(cells[0])
      if (found) { section = found; columns = null; return }
    }
    if (cells.every((cell) => !dash(cell))) return
    if (section === undefined || section === 'card') {
      const value = dash(cells[1] ?? ''), key = cells[0].toLowerCase().replace(/[^a-z]/g, '')
      if (key === 'apiname') card.name = value.replace(/\n/g, ' ')
      else if (key === 'apidescription') card.description = value
      else if (key === 'endpoint') {
        const match = /^(GET|POST|PUT|PATCH|DELETE|HEAD|OPTIONS)\b\s*:?\s*([^]*)$/i.exec(value)
        card.method = match?.[1].toLowerCase() ?? ''; card.url = (match?.[2] ?? value).replace(/\s+/g, '')
      } else if (key === 'sprint') card.sprint = value
      else if (key === 'userstory') card.userStory = value
      else if (key === 'usertype') card.userType = value
      else card.notes.push(cells.filter(Boolean).join(': '))
    } else if (section === 'sampleRequest' || section === 'sampleSuccess') card[section] = [card[section], cells.join('\n')].filter(Boolean).join('\n')
    else if (section === 'sampleErrors') card.sampleErrors.push(cells.join('\n'))
    else if (section === 'errors') { if (!/^(?:error )?code$/i.test(cells[0])) card.errors.push({ code: cells[0], message: cells.slice(1).join(' ').replace(/\n/g, ' ') }) }
    else if (cells.length === 1) { if (!/^(?:none|n\/a|no )\b/i.test(cells[0])) card.notes.push(cells[0]) }
    else if (section === 'responseHeaders') { if (!isHeaderRow(cells)) card.responseHeaders.push([cells[0], cells[1]]) }
    else if (isHeaderRow(cells)) columns = cells.map((cell) => COLUMNS.find(([pattern]) => pattern.test(cell.toLowerCase().replace(/[^a-z ]/g, '').trim()))?.[1] ?? 'description')
    else {
      const names = columns ?? DEFAULTS[section] ?? ['name', 'type', 'allowed', 'usage', 'description'], entry: Row = { name: '', type: '', allowed: '', usage: '', description: '' }
      cells.forEach((cell, index) => { const key = names[index] ?? 'description'; entry[key] = [entry[key], key === 'name' ? cell.replace(/\s+/g, '') : dash(cell)].filter(Boolean).join('\n') })
      if (entry.name) card[section].push(entry)
      else card.notes.push(cells.filter(Boolean).join(' '))
    }
  }
  word.content.forEach((block, index) => {
    if (block.kind === 'heading') {
      const next = word.content.slice(index + 1), end = next.findIndex((entry) => entry.kind === 'heading' && entry.level <= block.level)
      heading = block; section = undefined
      card = (end < 0 ? next : next.slice(0, end)).some(isCardTable) ? emptyCard(plainText(block.text)) : null
      // A chapter heading above the cards is no card of its own.
      if (card && next[0]?.kind === 'heading') card = null
      if (card) cards.push(card)
      else appendix.push(block)
      return
    }
    if (isCardTable(block) && (!card || card.url)) { card = emptyCard(heading && !cards.some((entry) => entry.heading === plainText((heading as { text: string }).text)) ? plainText((heading as { text: string }).text) : ''); cards.push(card); section = undefined }
    if (!card) { appendix.push(block); return }
    if (block.kind === 'table') for (const cells of block.rows) row(cells.map(cellText))
    else if (block.kind === 'paragraph') { const text = tidy(plainText(block.text)), found = sectionOf(text); if (found) { section = found; columns = null } else row([text]) }
    else if (block.kind === 'code') row([tidy(block.text)])
    else if (block.kind === 'list') row([cellText({ content: [block] })])
    else if (block.kind === 'image') card.notes.push(`[Picture ${block.src}]`)
  })
  return { cards, frontMatter: word.frontMatter, appendix }
}

// ------------------------------------------------------------- cards -> Word
const BANNER = '1C4B85', LABEL = '0F88A1'
const safe = (text: string) => formatInline([{ text }])
const white = (text: string, bold = false) => formatInline([{ text, color: 'FFFFFF', ...(bold ? { b: true as const } : {}) }])
const span = (colspan: number) => (colspan > 1 ? { colspan } : {})
const banner = (text: string): Cell[] => [{ text: white(text, true), colspan: 12, align: 'center', shade: BANNER }]
const labels = (texts: string[], spans: number[]): Cell[] => texts.map((text, index) => ({ text: white(text, true), align: 'center', shade: LABEL, ...span(spans[index]) }))
const values = (texts: string[], spans: number[], centred: number[] = []): Cell[] => texts.map((text, index) => ({ text: safe(text), ...span(spans[index]), ...(centred.includes(index) ? { align: 'center' as const } : {}) }))

export function writeCards(cards: Card[]): Block[] {
  return cards.flatMap((card): Block[] => {
    const rows: Cell[][] = [[{ text: 'API Definition Card', colspan: 12, align: 'center' }]]
    for (const [label, value] of [['API Name', card.name], ['API Description', card.description], ['End Point', `${card.method.toUpperCase()}: ${card.url}`], ['Sprint', card.sprint], ['User Story', card.userStory], ['User Type', card.userType]]) {
      rows.push([{ text: white(label, true), colspan: 3, shade: LABEL }, { text: safe(value || '-'), colspan: 9 }])
    }
    const table = (title: string, names: string[], spans: number[], lines: string[][], centred: number[], none: string) => {
      rows.push(banner(title), labels(names, spans))
      if (lines.length) rows.push(...lines.map((line) => values(line, spans, centred)))
      else rows.push([{ text: none, colspan: 12, align: 'center' }])
    }
    const elements = (title: string, list: Row[], none: string) => table(title, ['Element', 'Data Type', 'Allowed Value', 'Usage', 'Description'], [4, 2, 2, 1, 3], list.map((row) => [row.name, row.type, row.allowed, row.usage, row.description]), [1, 3], none)
    table('HTTP Request Headers', ['Element Name', 'Usage', 'Allowed Values', 'Description'], [3, 1, 3, 5], card.headers.map((row) => [row.name, row.usage, row.allowed, row.description]), [1, 2], 'None')
    table('Path Variables', ['Element Name', 'Data Type', 'Description'], [4, 3, 5], card.path.map((row) => [row.name, row.type, row.description]), [1], 'None')
    if (card.query.length || !card.body.length) elements('Query Parameters', card.query, 'None')
    if (card.body.length) elements('Request Elements', card.body, 'None')
    if (card.responseHeaders.length) table('HTTP Response Headers', ['Element Name', 'Element Value'], [5, 7], card.responseHeaders, [], 'None')
    elements('Response Elements', card.response, 'None')
    if (card.notes.length) rows.push(banner('Notes'), ...card.notes.map((note) => [{ text: safe(note), colspan: 12 }]))
    const blocks: Block[] = [{ kind: 'heading', text: safe(card.heading || card.name), level: 1 }, { kind: 'table', headerRows: 1, rows }]
    const sample = (title: string, text: string) => { if (text) blocks.push({ kind: 'table', headerRows: 1, rows: [[{ text: title }], [{ content: [{ kind: 'code', text }] }]] }) }
    sample('Sample Request', card.sampleRequest)
    sample('Sample Success Response', card.sampleSuccess)
    card.sampleErrors.forEach((text) => sample('Sample Error Response', text))
    if (card.errors.length) blocks.push({ kind: 'table', headerRows: 1, widths: [30, 70], rows: [[{ text: 'Error Codes', colspan: 2 }], ...card.errors.map(({ code, message }) => [{ text: safe(code) }, { text: safe(message) }])] })
    return blocks
  })
}
