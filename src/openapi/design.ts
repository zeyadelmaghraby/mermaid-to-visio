// The fixed look of API definition documents: change tracker, API index and one page-breaking card per API.
import { escapeXml } from '../wordyaml/xml'
import type { Block } from '../wordyaml/model'
import { cellText, type Card, type Row } from './cards'
import { formatSample } from './sample'

const NAVY = '1C4B85', TEAL = '0F88A1', BAND = 'EDEDED', LABEL = 'E8EEF6', GREY = '6B7280', LINE = 'BFC5CC', INK = '111827'
const METHOD: Record<string, string> = { get: '0F7B3F', post: 'B45309', put: '1D4ED8', patch: '1D4ED8', delete: 'B91C1C' }
const RTL = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC](?:[^A-Za-z"\n]*[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC])?|[^\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]+/g

interface Look { font?: string; b?: boolean; i?: boolean; color?: string; size: number }
const format = ({ font = 'Aptos', b, i, color, size }: Look, rtl = false) => `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}" w:cs="${rtl ? 'DIN Next LT Arabic' : font}"/>${b ? '<w:b/><w:bCs/>' : ''}${i ? '<w:i/>' : ''}${color ? `<w:color w:val="${color}"/>` : ''}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>${rtl ? '<w:rtl/>' : ''}</w:rPr>`
const run = (text: string, look: Look) => (text.match(RTL) ?? []).map((part) => `<w:r>${format(look, /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/.test(part))}<w:t xml:space="preserve">${escapeXml(part)}</w:t></w:r>`).join('')
const paragraph = (runs: string, { center = false, keep = false, before = 0, after = 0, line = '' } = {}) => `<w:p><w:pPr>${keep ? '<w:keepNext/>' : ''}<w:spacing w:before="${before}" w:after="${after}"${line}/>${center ? '<w:jc w:val="center"/>' : ''}</w:pPr>${runs}</w:p>`
const spacer = (after = 80) => paragraph('', { after })
export const pageBreak = '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>'
let bookmark = 100
export const heading = (text: string, name: string) => `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext/><w:spacing w:before="360" w:after="160"/></w:pPr><w:bookmarkStart w:id="${++bookmark}" w:name="${name}"/>${run(text, { font: 'Aptos Display', color: NAVY, size: 36 })}<w:bookmarkEnd w:id="${bookmark}"/></w:p>`

const borders = (color: string) => `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="${color}"/>`).join('')}</w:tblBorders>`
const table = (grid: number[], rows: string[], border: string | null = LINE) => `<w:tbl><w:tblPr><w:tblW w:w="${grid.reduce((sum, width) => sum + width, 0)}" w:type="dxa"/><w:jc w:val="center"/>${border ? borders(border) : ''}<w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`
const row = (cells: string, header = false) => `<w:tr><w:trPr><w:cantSplit/>${header ? '<w:tblHeader/>' : ''}</w:trPr>${cells}</w:tr>`
const margins = (top: number, left: number, right = left) => `<w:tcMar><w:top w:w="${top}" w:type="dxa"/><w:left w:w="${left}" w:type="dxa"/><w:bottom w:w="${top}" w:type="dxa"/><w:right w:w="${right}" w:type="dxa"/></w:tcMar>`
interface CellOptions { span?: number; fill?: string; margin?: string; middle?: boolean; border?: string }
const cell = (width: number, content: string, { span = 1, fill, margin = margins(50, 90), middle = true, border = '' }: CellOptions = {}) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${border}${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}${margin}${middle ? '<w:vAlign w:val="center"/>' : ''}</w:tcPr>${content}</w:tc>`
const lines = (text: string, look: Look, center = false) => text.split('\n').map((line) => paragraph(run(line, look), { center })).join('')

// A plain grid: teal header, then rows that alternate white and grey.
interface Column { title: string; width: number; center?: boolean; draw?: (value: string, index: number) => string }
function grid(columns: Column[], values: string[][], size = 18) {
  return table(columns.map((column) => column.width), [
    row(columns.map((column) => cell(column.width, paragraph(run(column.title, { b: true, color: 'FFFFFF', size }), { center: column.center }), { fill: TEAL })).join(''), true),
    ...values.map((line, index) => row(columns.map((column, at) => cell(column.width, column.draw?.(line[at] ?? '', index) ?? lines(line[at] ?? '', { size }, column.center), { fill: index % 2 ? BAND : undefined })).join(''))),
  ])
}

const CODE = { line: ' w:line="240" w:lineRule="auto"' }
const codeLine = (text: string, look: Partial<Look> = {}) => paragraph(run(text, { font: 'Consolas', color: '1F2937', size: 16, ...look }), CODE)
const codeCell = (content: string, width: number) => cell(width, content, { middle: false, fill: 'F4F6F8', margin: margins(90, 160, 110),
  border: `<w:tcBorders><w:top w:val="nil"/><w:left w:val="single" w:sz="18" w:space="0" w:color="${TEAL}"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/><w:right w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/></w:tcBorders>` })
export const codeBox = (text: string, width: number) => table([width], [`<w:tr>${codeCell(text.split('\n').map((line) => codeLine(line.replace(/\t/g, '    '))).join(''), width)}</w:tr>`], null)

// Title bar, then the request or status line, grey headers, a blank line and the indented JSON.
function sample(title: string, text: string) {
  const isBody = /^\s*[{[]/.test(text), blank = text.indexOf('\n\n'), head = isBody ? [] : (blank < 0 ? text : text.slice(0, blank)).split('\n'), body = isBody ? text : blank < 0 ? '' : text.slice(blank + 2)
  const content = [...head.map((line, index) => codeLine(line, index && !/^HTTP\//.test(line) ? { color: '4B5563' } : { b: true, color: NAVY })), ...(head.length && body ? [codeLine('')] : []), ...(body ? body.split('\n').map((line) => codeLine(line)) : [])].join('')
  return table([9360], [`<w:tr>${cell(9360, paragraph(run(title, { b: true, color: 'FFFFFF', size: 19 }), { keep: true }), { fill: NAVY, margin: margins(50, 110), middle: false })}</w:tr>`, `<w:tr>${codeCell(content, 9360)}</w:tr>`], null)
}

function cardTable(card: Card) {
  const longest = Math.max(0, ...[...card.path, ...card.query, ...card.body, ...card.response].map((entry) => entry.name.length))
  const widths = longest > 45 ? [3800, 1300, 1300, 800, 2160] : [2650, 1400, 1500, 760, 3050]
  const width = (from: number, span: number) => widths.slice(from, from + span).reduce((sum, value) => sum + value, 0)
  const wide = { span: 5, margin: margins(60, 90), middle: false }
  const banner = (title: string, size = 20) => row(cell(9360, paragraph(run(title, { b: true, color: 'FFFFFF', size }), { center: true, keep: true }), { ...wide, fill: NAVY }))
  const field = (label: string, content: string) => row(cell(widths[0], paragraph(run(label, { b: true, color: NAVY, size: 18 })), { fill: LABEL }) + cell(width(1, 4), content, { span: 4 }))
  const plain = (text: string) => lines(text || '-', { size: 18 })
  const section = (title: string, columns: [string, number][], values: string[][], none: string) => {
    let from = 0
    const layout = columns.map(([name, span]) => { const entry = { name, span, width: width(from, span) }; from += span; return entry })
    if (!values.length) return [banner(title), row(cell(9360, paragraph(run(none, { i: true, color: GREY, size: 17 }), { center: true }), wide))]
    return [banner(title), row(layout.map((entry) => cell(entry.width, paragraph(run(entry.name, { b: true, color: 'FFFFFF', size: 17 }), { center: true, keep: true }), { span: entry.span, fill: TEAL })).join('')),
      ...values.map((line, index) => row(layout.map((entry, at) => cell(entry.width, at === 0 ? elementName(line[0]) : entry.name === 'Usage' ? paragraph(run(line[at], { size: 17 }), { center: true }) : entry.name === 'Description' ? describe(line[at]) : paragraph(run(line[at], { size: 17 })), { span: entry.span, fill: index % 2 ? BAND : undefined })).join('')))]
  }
  // Conditional fields show C, with the rule under the description.
  const usage = (entry: Row) => (/^(?:R|O|)$/.test(entry.usage) ? entry.usage : 'C'), text = (entry: Row) => entry.description + (usage(entry) === 'C' ? `\nUsage: ${entry.usage}` : '')
  const elements = (title: string, list: Row[], none: string) => section(title, [['Element', 1], ['Data Type', 1], ['Allowed Value', 1], ['Usage', 1], ['Description', 1]], list.map((entry) => [entry.name, entry.type, entry.allowed, usage(entry), text(entry)]), none)
  return table(widths, [
    banner('API Definition Card', 22), field('API Name', plain(card.name)), field('API Description', plain(card.description)),
    field('End Point', paragraph(run(card.method.toUpperCase(), { font: 'Consolas', b: true, color: METHOD[card.method] ?? NAVY, size: 18 }) + run(`  ${card.url}`, { font: 'Consolas', color: INK, size: 17 }))),
    field('Sprint', plain(card.sprint)), field('User Story', plain(card.userStory)), field('User Type', plain(card.userType)), ...card.notes.map((note) => { const own = /^([^:\n]{1,25}): ([^]+)$/.exec(note); return own ? field(own[1], plain(own[2])) : field('Note', plain(note)) }),
    ...section('HTTP Request Headers', [['Element Name', 1], ['Allowed Values', 2], ['Usage', 1], ['Description', 1]], card.headers.map((entry) => [entry.name, entry.allowed, usage(entry), text(entry)]), 'None'),
    ...section('Path Variables', [['Element Name', 1], ['Data Type', 1], ['Description', 3]], card.path.map((entry) => [entry.name, entry.type, entry.description]), 'None - no path variables required'),
    ...elements('Query Parameters', card.query, 'None - no query parameters required'),
    ...(card.body.length ? elements('Request Elements', card.body, '') : []),
    ...section('HTTP Response Headers', [['Element Name', 2], ['Element Value', 3]], card.responseHeaders, 'None'),
    ...elements('Response Elements', card.response, 'None - no response elements defined'),
  ])
}
// "system/id": the parent path is grey, so the field itself stands out.
function elementName(name: string) {
  const at = name.lastIndexOf('/') + 1
  return paragraph(at ? run(name.slice(0, at), { color: GREY, size: 17 }) + run(name.slice(at), { color: INK, size: 17 }) : run(name, { b: true, color: INK, size: 17 }))
}
const describe = (text: string) => text.split('\n').filter((line, index) => line || !index).map((line) => paragraph(run(line, /^Usage: /.test(line) ? { i: true, color: 'B45309', size: 16 } : { size: 17 }))).join('')

export interface ApiDocument { cards: Card[]; changeLog: string[][]; changeColumns: string[]; appendix: Block[] }
export function drawApiDocument({ cards, changeLog, changeColumns, appendix }: ApiDocument): Block[] {
  const xml: string[] = [], id = (index: number) => `api_${String(index + 1).padStart(2, '0')}`
  if (changeLog.length) {
    const wide = changeColumns.map((name) => /description|change/i.test(name)), usual = changeColumns.join() === 'Author,Date,Use Case,Description'
    const rest = 9360 - changeColumns.filter((_, index) => !wide[index]).length * 1500
    xml.push(heading('Change Tracker', 'change_tracker'), grid(changeColumns.map((title, index) => ({ title, width: usual ? [1900, 1300, 1100, 5060][index] : wide.includes(true) ? (wide[index] ? Math.floor(rest / wide.filter(Boolean).length) : 1500) : Math.floor(9360 / changeColumns.length), center: /^(?:date|use case|version)$/i.test(title) })), changeLog), spacer(120))
  }
  xml.push(heading('API Index', 'api_index'), grid([
    { title: '#', width: 500, center: true },
    { title: 'API', width: 3400, draw: (value, index) => paragraph(`<w:hyperlink w:anchor="${id(index)}" w:history="1">${run(value, { color: NAVY, size: 18 })}</w:hyperlink>`) },
    { title: 'Method', width: 900, center: true, draw: (value) => paragraph(run(value, { b: true, color: METHOD[value.toLowerCase()] ?? NAVY, size: 16 }), { center: true }) },
    { title: 'End Point', width: 3810 },
    { title: 'Page', width: 750, center: true, draw: (_, index) => { const look = format({ color: '1F2937', size: 18 }), mark = (type: string) => `<w:r>${look}<w:fldChar w:fldCharType="${type}"/></w:r>`; return paragraph(`${mark('begin')}<w:r>${look}<w:instrText xml:space="preserve"> PAGEREF ${id(index)} \\h </w:instrText></w:r>${mark('separate')}<w:r>${look}<w:t>–</w:t></w:r>${mark('end')}`, { center: true }) } },
  ], cards.map((card, index) => [String(index + 1), (card.heading || card.name).replace(/\s+API\b/, ''), card.method.toUpperCase(), card.url.replace(/^https?:\/\/[^/]*/i, ''), ''])),
  paragraph(run('Usage: ', { b: true, color: NAVY, size: 17 }) + run('R = Required, O = Optional, C = Conditional (the rule is shown under the element description). Element paths use / for nested fields and [i] for list items.', { color: GREY, size: 17 }), { before: 160 }))

  cards.forEach((card, index) => {
    xml.push(pageBreak, heading(`${index + 1}. ${card.heading || card.name}`, id(index)), cardTable(card), spacer())
    if (card.sampleRequest) xml.push(sample('Sample Request', card.sampleRequest), spacer())
    if (card.sampleSuccess) xml.push(sample('Sample Success Response', card.sampleSuccess), spacer())
    for (const text of card.sampleErrors) xml.push(sample('Sample Error Response', text), spacer())
    if (card.errors.length) xml.push(table([9360], [row(cell(9360, paragraph(run('UFS Error Codes', { b: true, color: 'FFFFFF', size: 19 }), { keep: true }), { fill: NAVY, margin: margins(50, 110), middle: false }))], NAVY),
      grid([{ title: 'Error Code', width: 2000 }, { title: 'HTTP Status', width: 1200, center: true }, { title: 'Description', width: 6160 }], card.errors.map((error) => [error.code, error.status, error.message]), 17))
  })

  const blocks: Block[] = [{ kind: 'xml', xml: xml.join('') }]
  let title = ''
  appendix.forEach((block, index) => {
    if (block.kind === 'heading' && block.level === 1) { blocks.push({ kind: 'xml', xml: pageBreak + heading(cellText({ text: block.text }), `appendix_${index + 1}`) }); return }
    const single = block.kind === 'table' && block.rows.every((cells) => cells.length === 1) ? block.rows.map((cells) => cellText(cells[0])) : null
    if (!single?.some((text) => /^sample\b/i.test(text)) && !title) { blocks.push(block); return }
    for (const text of single ?? []) {
      if (title) { blocks.push({ kind: 'xml', xml: sample(title, formatSample(text)) + spacer() }); title = '' } else title = text
    }
  })
  blocks.push({ kind: 'xml', xml: spacer(0) })
  return blocks
}
