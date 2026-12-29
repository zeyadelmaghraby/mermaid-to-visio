// Document model + a Word layout -> .docx. The layout keeps its styles, headers, footers, cover and page setup.
// The app always uses the fixed layout of builtin.ts; the engine also accepts any other Word file.
import type JSZip from 'jszip'
import { codeBox } from '../openapi/design'
import { builtinTemplate, CLASSIFICATION } from './builtin'
import { parseInline, plainText, type Run } from './inline'
import { eachBlock, type Align, type Block, type Cell, type Direction, type ListItem, type ListType, type WordDocument } from './model'
import { firstDirection } from './read'
import { attr, copyXml, escapeXml, find, kid, kids, on, openWord, PACKAGE_RELS, parseXml, R, readPart, readRels, relsPath, resolvePath, serializePart, val, W } from './xml'

export type Placement = 'auto' | 'replace' | 'append'
export interface RenderOptions { placement: Placement; tableLook: string; frontMatter?: boolean }

const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const CONTENT = /^\s*\{\{\s*content\s*\}\}\s*$/i
const PLACEHOLDER = /\{\{\s*([^{}]+?)\s*\}\}/g
const RUN_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang']
const TABLE_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize', 'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook']
const CELL_ORDER = ['tcW', 'gridSpan', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark']
const PARAGRAPH_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl']
const HIGHLIGHTS = ['black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray']
const LIST_FORMATS: Record<Exclude<ListType, 'bullet' | 'outline'>, string> = { number: 'decimal', letter: 'lowerLetter', 'upper-letter': 'upperLetter', roman: 'lowerRoman', 'upper-roman': 'upperRoman' }
const normal = (name: string) => name.toLowerCase().replace(/[\s_-]+/g, '')

type Props = Record<string, string>
const props = (element: Element | undefined, skip: string[] = []): Props => Object.fromEntries(kids(element).filter((child) => !skip.includes(child.localName)).map((child) => [child.localName, copyXml(child)]))
const ordered = (tag: string, properties: Props, order: string[]) => {
  const body = order.map((name) => properties[name] ?? '').join('')
  return body ? `<w:${tag}>${body}</w:${tag}>` : ''
}
const element = (name: string, attributes: Record<string, string | number>) => `<w:${name}${Object.entries(attributes).map(([key, value]) => ` w:${key}="${escapeXml(String(value))}"`).join('')}/>`

interface TableLook { table: Props; header: { cell: Props; paragraph: Props; run: Props; row: Props }; body: { cell: Props; paragraph: Props; run: Props }; direct: boolean }
interface Context { width: number; look?: TableLook; part?: 'header' | 'body'; nested: boolean }

class Template {
  zip: JSZip; main: string
  document!: Document; body!: Element; styles!: Document; stylesPath!: string
  numbering?: Document; numberingPath?: string
  types!: Document; rels!: Document
  changed = new Map<string, Document>()
  notices = new Set<string>()
  constructor(zip: JSZip, main: string) { this.zip = zip; this.main = main }

  static async open(bytes: ArrayBuffer | Uint8Array, name: string) {
    if (/\.(?:docm|dotm)$/i.test(name)) throw new Error('This template contains macros. In Word, save it as a .docx or .dotx template and choose it again.')
    const { zip, main } = await openWord(bytes, name)
    const template = new Template(zip, main)
    template.document = (await readPart(zip, main))!
    if (template.document.documentElement.namespaceURI !== W) throw new Error('This template is saved as "Strict Open XML". In Word, use Save As → Word Document (.docx) and choose it again.')
    template.body = find(template.document, 'body')[0]
    template.types = (await readPart(zip, '[Content_Types].xml'))!
    template.rels = await readPart(zip, relsPath(main)) ?? parseXml(`<Relationships xmlns="${PACKAGE_RELS}"/>`, 'relationships')
    const parts = [...(await readRels(zip, main)).values()]
    template.stylesPath = parts.find((rel) => rel.type === 'styles')?.target ?? ''
    const styles = await readPart(zip, template.stylesPath)
    if (!styles) throw new Error('This template has no styles. Open it in Word, save it again and retry.')
    template.styles = styles
    template.numberingPath = parts.find((rel) => rel.type === 'numbering')?.target
    template.numbering = await readPart(zip, template.numberingPath)
    return template
  }

  // ------------------------------------------------------------ package
  relationship(type: string, target: string, external = false) {
    const root = this.rels.documentElement, used = new Set(kids(root).map((entry) => entry.getAttribute('Id')))
    let index = 1
    while (used.has(`rIdY${index}`)) index++
    const entry = this.rels.createElementNS(PACKAGE_RELS, 'Relationship')
    entry.setAttribute('Id', `rIdY${index}`)
    entry.setAttribute('Type', `${R}/${type}`)
    entry.setAttribute('Target', target)
    if (external) entry.setAttribute('TargetMode', 'External')
    root.append(entry)
    return `rIdY${index}`
  }
  contentType(kind: 'Default' | 'Override', key: string, type: string) {
    const root = this.types.documentElement, name = kind === 'Default' ? 'Extension' : 'PartName'
    const existing = kids(root, kind).find((entry) => entry.getAttribute(name)?.toLowerCase() === key.toLowerCase())
    const entry = existing ?? this.types.createElementNS(root.namespaceURI, kind)
    entry.setAttribute(name, key)
    if (!existing || kind === 'Override') entry.setAttribute('ContentType', type)
    if (!existing) { if (kind === 'Default') root.prepend(entry); else root.append(entry) }
  }
  addPart(name: string, type: string, xml: string) {
    const path = resolvePath(this.main, name)
    this.relationship(type, `/${path}`)
    this.contentType('Override', `/${path}`, `${OFFICE}.${type}+xml`)
    const document = parseXml(xml, path)
    this.changed.set(path, document)
    return { path, document }
  }
  fragment(document: Document, xml: string): Element[] {
    const root = parseXml(`<x xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">${xml}</x>`, 'generated content').documentElement
    return kids(root).map((child) => document.importNode(child, true))
  }

  // ------------------------------------------------------------- styles
  private index?: { count: number; list: Element[]; names: Map<string, Element>; ids: Map<string, Element> }
  // Styles are looked up for every paragraph, so they are indexed until one is added.
  private styleIndex() {
    const root = this.styles.documentElement
    if (this.index?.count !== root.childElementCount) {
      const list = kids(root, 'style'), names = new Map<string, Element>(), ids = new Map<string, Element>()
      for (const entry of list) {
        const name = `${attr(entry, 'type')}|${val(entry, 'name')?.toLowerCase()}`, id = attr(entry, 'styleId') ?? ''
        if (!names.has(name)) names.set(name, entry)
        if (!ids.has(id)) ids.set(id, entry)
      }
      this.index = { count: root.childElementCount, list, names, ids }
    }
    return this.index!
  }
  styleList = () => this.styleIndex().list
  style(name: string, type = 'paragraph') { return this.styleIndex().names.get(`${type}|${name.toLowerCase()}`) }
  byId(id: string | undefined) { return id ? this.styleIndex().ids.get(id) : undefined }
  *chain(style: Element | undefined): Generator<Element> {
    const seen = new Set<Element>()
    for (let next = style; next && !seen.has(next); next = this.byId(val(next, 'basedOn'))) { seen.add(next); yield next }
  }
  headingLevel(paragraph: Element): number | undefined {
    for (const style of this.chain(this.byId(val(kid(paragraph, 'pPr'), 'pStyle')))) {
      const match = /^heading ([1-9])$/i.exec(val(style, 'name') ?? ''), outline = val(kid(style, 'pPr'), 'outlineLvl')
      if (match) return Number(match[1])
      if (outline !== undefined) return Number(outline) < 9 ? Number(outline) + 1 : undefined
    }
    return undefined
  }
  headingStyle(level: number): Element {
    const find = (at: number) => this.style(`heading ${at}`) ?? this.styleList().find((entry) => attr(entry, 'type') === 'paragraph' && !/^toc/i.test(val(entry, 'name') ?? '') && val(kid(entry, 'pPr'), 'outlineLvl') === String(at - 1))
    const existing = find(level)
    if (existing) return existing
    // The template never used this level: continue the look of its nearest heading.
    let nearest: Element | undefined
    for (let at = level - 1; at > 0 && !nearest; at--) nearest = find(at)
    const id = `YamlHeading${level}`, numPr = kid(kid(nearest, 'pPr'), 'numPr'), base = this.styleList().find((entry) => attr(entry, 'type') === 'paragraph' && attr(entry, 'default') === '1')
    const paragraph = props(kid(nearest, 'pPr'), ['numPr', 'pageBreakBefore'])
    if (numPr && val(numPr, 'numId') !== '0') paragraph.numPr = `<w:numPr><w:ilvl w:val="${level - 1}"/>${element('numId', { val: val(numPr, 'numId') ?? 0 })}</w:numPr>`
    paragraph.outlineLvl = element('outlineLvl', { val: level - 1 })
    paragraph.keepNext = '<w:keepNext/>'
    const run = props(kid(nearest, 'rPr'))
    if (!nearest) Object.assign(run, { b: '<w:b/>', bCs: '<w:bCs/>' })
    const size = Number(val(kid(nearest, 'rPr'), 'sz') ?? 0)
    if (size > 24) { run.sz = element('sz', { val: Math.max(22, size - 4) }); run.szCs = element('szCs', { val: Math.max(22, size - 4) }) }
    const [added] = this.fragment(this.styles, `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="heading ${level}"/>${base ? element('basedOn', { val: attr(base, 'styleId')! }) : ''}<w:qFormat/>${ordered('pPr', paragraph, PARAGRAPH_ORDER)}${ordered('rPr', run, RUN_ORDER)}</w:style>`)
    this.styles.documentElement.append(added)
    this.notices.add(`The template has no Heading ${level} style; one was added that follows its other headings.`)
    return added
  }
  ensure(name: string, type: 'paragraph' | 'character', xml: string) {
    const existing = this.style(name, type)
    if (existing) return attr(existing, 'styleId')!
    const id = `Yaml${name.replace(/\s/g, '')}`
    this.styles.documentElement.append(...this.fragment(this.styles, `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${name}"/>${xml}</w:style>`))
    return id
  }

  // --------------------------------------------------------- where to write
  blocks = () => kids(this.body).filter((child) => child.localName !== 'sectPr')
  marker() {
    for (const paragraph of find(this.body, 'p')) {
      if (!CONTENT.test(texts(paragraph).map((node) => node.textContent).join(''))) continue
      let top = paragraph
      while (top.parentElement && top.parentElement !== this.body) {
        if (!['sdtContent', 'sdt'].includes(top.parentElement.localName)) return undefined
        top = top.parentElement
      }
      return top
    }
    return undefined
  }
  firstHeading = () => this.blocks().find((block) => (block.localName === 'p' ? [block] : block.localName === 'sdt' ? find(block, 'p') : []).some((paragraph) => this.headingLevel(paragraph) !== undefined && hasContent(paragraph)))

  plan(placement: Placement): { remove: Element[]; before: Element | null; kept: Element[]; label: string } {
    const blocks = this.blocks(), marker = this.marker(), heading = this.firstHeading()
    if (placement === 'replace') return { remove: blocks, before: null, kept: [], label: 'Replaces all text in the template; only its styles, header, footer and page setup are used.' }
    if (marker && placement === 'auto') return { remove: [marker], before: marker, kept: blocks.slice(0, blocks.indexOf(marker)), label: 'Content goes where the template says {{content}}.' }
    if (heading && placement === 'auto') {
      const at = blocks.indexOf(heading), text = find(heading, 't').map((node) => node.textContent).join('').trim()
      return { remove: blocks.slice(at), before: heading, kept: blocks.slice(0, at), label: `Keeps everything before the heading "${text}" and replaces the sample text from there on.` }
    }
    let end = blocks.length
    while (end && !hasContent(blocks[end - 1]) && !kid(kid(blocks[end - 1], 'pPr'), 'sectPr')) end--
    return { remove: blocks.slice(end), before: null, kept: blocks.slice(0, end), label: end ? 'Adds the content after everything in the template.' : 'The template has no text of its own; its styles, header, footer and page setup are used.' }
  }

  // -------------------------------------------------------------- tables
  sampleTables(): Element[] {
    const heading = this.firstHeading(), tables = find(this.body, 'tbl').filter((table) => {
      const rows = kids(table, 'tr'), header = rows[0] && kids(rows[0], 'tc')
      return rows.length > 1 && header.length > 1 && (on(kid(rows[0], 'trPr'), 'tblHeader') || header.every((cell) => /^(?!auto|FFFFFF)/i.test(attr(kid(kid(cell, 'tcPr'), 'shd'), 'fill') ?? 'auto')) || this.hasFirstRow(this.byId(val(kid(table, 'tblPr'), 'tblStyle'))))
    })
    // Sample tables in the body describe the look better than the cover's.
    const after = heading ? tables.filter((table) => heading.compareDocumentPosition(table) & 4) : []
    return [...after, ...tables.filter((table) => !after.includes(table))]
  }
  hasFirstRow = (style: Element | undefined) => [...this.chain(style)].some((entry) => kids(entry, 'tblStylePr').some((part) => attr(part, 'type') === 'firstRow'))
  tableStyles = () => this.styleList().filter((entry) => attr(entry, 'type') === 'table' && attr(entry, 'default') !== '1' && !/^(?:normal table|table normal)$/i.test(val(entry, 'name') ?? ''))

  look(id: string): TableLook {
    const empty = () => ({ cell: {} as Props, paragraph: {} as Props, run: {} as Props, row: {} as Props })
    const samples = this.sampleTables()
    const styled = (style: Element | undefined): TableLook => {
      const look: TableLook = { table: {}, header: empty(), body: empty(), direct: false }
      if (style) look.table.tblStyle = element('tblStyle', { val: attr(style, 'styleId')! })
      if (!style || /^table grid$/i.test(val(style, 'name') ?? '')) {
        look.body.paragraph.spacing = look.header.paragraph.spacing = '<w:spacing w:before="40" w:after="40"/>'
        if (!style) look.table.tblBorders = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('')}</w:tblBorders>`
      }
      if (!this.hasFirstRow(style)) { look.header.run = { b: '<w:b/>', bCs: '<w:bCs/>' }; look.header.cell.shd = '<w:shd w:val="clear" w:color="auto" w:fill="E7EBE9"/>' }
      return look
    }
    if (id.startsWith('style:')) return styled(this.byId(id.slice(6)))
    const sample = samples[id.startsWith('sample:') ? Number(id.slice(7)) : 0]
    if (!sample) {
      // Without a sample table: the team's own style, else the plain grid.
      const all = this.tableStyles(), own = all.filter((style) => attr(style, 'customStyle') === '1')
      return styled(own.find((style) => this.hasFirstRow(style)) ?? all.find((style) => /^table grid$/i.test(val(style, 'name') ?? '')) ?? all[0])
    }
    const read = (row: Element) => {
      const cells = kids(row, 'tc'), cell = cells.find((entry) => find(entry, 't').length) ?? cells[0], paragraph = kid(cell, 'p')
      const run = find(paragraph ?? cell, 'r').find((entry) => find(entry, 't').length)
      return { cell: props(kid(cell, 'tcPr'), ['tcW', 'gridSpan', 'vMerge', 'hMerge', 'cnfStyle']), paragraph: props(kid(paragraph, 'pPr'), ['numPr', 'sectPr', 'cnfStyle', 'pageBreakBefore']),
        run: props(run ? kid(run, 'rPr') : kid(kid(paragraph, 'pPr'), 'rPr'), ['rtl', 'lang', 'highlight', 'noProof']), row: props(kid(row, 'trPr'), ['cnfStyle', 'gridBefore', 'gridAfter', 'ins', 'del']) }
    }
    const rows = kids(sample, 'tr'), body = read(rows[1])
    // Body text keeps its size and font, but one bold or centred sample cell must not style them all.
    for (const key of ['b', 'bCs', 'i', 'iCs', 'color', 'u']) delete body.run[key]
    delete body.paragraph.jc
    delete body.cell.shd
    return { table: props(kid(sample, 'tblPr'), ['tblpPr', 'tblOverlap', 'tblW', 'tblLayout', 'tblLook', 'bidiVisual', 'tblCaption', 'tblDescription']), header: read(rows[0]), body, direct: true }
  }
}

const texts = (paragraph: Element) => find(paragraph, 't').filter((node) => { let up = node.parentElement; while (up && up.localName !== 'p') up = up.parentElement; return up === paragraph })
const hasContent = (block: Element) => ['t', 'drawing', 'pict', 'object', 'tbl', 'br'].some((name) => block.localName === name || find(block, name).some((node) => name !== 't' || node.textContent?.trim())) || block.localName === 'tbl'

async function headerParts(template: Template): Promise<Document[]> {
  const documents: Document[] = []
  for (const rel of (await readRels(template.zip, template.main)).values()) {
    if (!['header', 'footer'].includes(rel.type) || !template.zip.file(rel.target)) continue
    const document = template.changed.get(rel.target) ?? (await readPart(template.zip, rel.target))!
    template.changed.set(rel.target, document)
    documents.push(document)
  }
  return documents
}

// ------------------------------------------------------------------ writer
class Writer {
  template: Template; word: WordDocument; look: TableLook; bodyStyle?: string
  bookmark = 90000; drawing = 90000; ids: Set<string>
  media = new Map<string, { rel: string; width: number; height: number }>()
  links = new Map<string, string>()
  lists = new Map<string, number>()
  outlineRoot = 0
  constructor(template: Template, word: WordDocument, tableLook: string, blocks: Block[]) {
    this.template = template; this.word = word; this.look = template.look(tableLook)
    this.ids = new Set([...eachBlock(blocks)].flatMap((block) => ('id' in block && block.id ? [block.id] : [])))
  }
  note(message: string) { this.template.notices.add(message) }

  // ---- inline
  runs(text: string, base: Props = {}, paragraphDir: Direction = firstDirection(plainText(text))) {
    return parseInline(text).map((run) => {
      if (run.link === undefined) return this.run(run, base, paragraphDir)
      const anchor = run.link.startsWith('#') ? run.link.slice(1) : undefined
      if (anchor !== undefined ? !this.ids.has(anchor) : !/^(?:https?:|mailto:|tel:|ftp:|file:|[^:]*$)/i.test(run.link)) {
        this.note(`The link to "${run.link}" has no target in this document and was written as plain text.`)
        return this.run(run, base, paragraphDir)
      }
      const style = this.template.ensure('Hyperlink', 'character', '<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>')
      const inner = this.run(run, { ...base, rStyle: element('rStyle', { val: style }) }, paragraphDir)
      if (anchor !== undefined) return `<w:hyperlink w:anchor="${escapeXml(anchor)}" w:history="1">${inner}</w:hyperlink>`
      if (!this.links.has(run.link)) this.links.set(run.link, this.template.relationship('hyperlink', run.link.replace(/\s/g, '%20'), true))
      return `<w:hyperlink r:id="${this.links.get(run.link)}" w:history="1">${inner}</w:hyperlink>`
    }).join('')
  }
  run(run: Run, base: Props, paragraphDir: Direction) {
    const properties: Props = { ...base }
    if (run.b) Object.assign(properties, { b: '<w:b/>', bCs: '<w:bCs/>' })
    if (run.i) Object.assign(properties, { i: '<w:i/>', iCs: '<w:iCs/>' })
    if (run.u) properties.u = '<w:u w:val="single"/>'
    if (run.s) properties.strike = '<w:strike/>'
    if (run.sup || run.sub) properties.vertAlign = element('vertAlign', { val: run.sup ? 'superscript' : 'subscript' })
    if (run.color) properties.color = element('color', { val: run.color })
    if (run.mark) {
      const mark = HIGHLIGHTS.find((name) => name.toLowerCase() === run.mark!.toLowerCase())
      if (mark) properties.highlight = element('highlight', { val: mark })
      else this.note(`"${run.mark}" is not a Word highlight colour; use yellow, green, cyan, red or similar.`)
    }
    // Arabic and Hebrew need the complex-script flag to use the right font and order.
    const segments = run.text.match(/[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC](?:[^A-Za-z\u00C0-\u024F\n\t]*[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC])*|\n|\t|[^\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC\n\t]+/g) ?? []
    return segments.map((segment) => {
      const rtl = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/.test(segment) || (paragraphDir === 'rtl' && !/[A-Za-z\u00C0-\u024F]/.test(segment))
      const content = segment === '\n' ? '<w:br/>' : segment === '\t' ? '<w:tab/>' : `<w:t xml:space="preserve">${escapeXml(segment)}</w:t>`
      return `<w:r>${ordered('rPr', rtl ? { ...properties, rtl: '<w:rtl/>' } : properties, RUN_ORDER)}${content}</w:r>`
    }).join('')
  }
  paragraph(text: string, properties: Props, options: { base?: Props; align?: Align; dir?: Direction; id?: string; caption?: boolean } = {}) {
    const dir = options.dir ?? firstDirection(plainText(text)), result = { ...properties }
    if (dir === 'rtl') result.bidi = '<w:bidi/>'
    else if (options.dir === 'ltr') result.bidi = '<w:bidi w:val="0"/>'
    const align = options.align && { left: dir === 'rtl' ? 'right' : 'left', right: dir === 'rtl' ? 'left' : 'right', center: 'center', justify: 'both' }[options.align]
    if (align) result.jc = element('jc', { val: align })
    let content = this.runs(text, options.base, dir)
    if (options.caption) {
      // "Figure 3: ..." gets a live number so lists of figures and cross-references keep working.
      const match = /^(\p{L}+) (\d+)(?![-.\d])/u.exec(plainText(text))
      if (match && text.startsWith(match[0])) {
        const simple = (code: string, value: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${value}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`
        content = `${this.runs(`${match[1]} `, options.base, dir)}${simple(`SEQ ${escapeXml(match[1])} \\* ARABIC`, match[2])}${this.runs(text.slice(match[0].length), options.base, dir)}`
      }
    }
    if (options.id) content = `<w:bookmarkStart w:id="${++this.bookmark}" w:name="${escapeXml(options.id)}"/>${content}<w:bookmarkEnd w:id="${this.bookmark}"/>`
    return `<w:p>${ordered('pPr', result, PARAGRAPH_ORDER)}${content}</w:p>`
  }

  // ---- lists
  numbering() {
    if (!this.template.numbering) {
      const { path, document } = this.template.addPart('numbering.xml', 'numbering', `<w:numbering xmlns:w="${W}"/>`)
      this.template.numbering = document; this.template.numberingPath = path
    }
    return this.template.numbering.documentElement
  }
  ownAbstract(type: ListType) {
    const root = this.numbering(), key = `abstract:${type}`
    if (this.lists.has(key)) return this.lists.get(key)!
    const id = Math.max(0, ...kids(root, 'abstractNum').map((entry) => Number(attr(entry, 'abstractNumId')))) + 1
    const levels = Array.from({ length: 9 }, (_, level) => {
      const format = type === 'bullet' ? 'bullet' : type === 'outline' ? 'decimal' : LIST_FORMATS[type]
      const label = type === 'bullet' ? ['•', '○', '▪'][level % 3] : type === 'outline' ? (level ? Array.from({ length: level + 1 }, (__, index) => `%${index + 1}`).join('.') : '%1.') : `%${level + 1}.`
      const hanging = type === 'outline' ? 432 + level * 180 : 360
      return `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${label}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 + level * 360 + (type === 'outline' ? level * 180 : 0)}" w:hanging="${hanging}"/></w:pPr>${type === 'bullet' ? '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:hint="default"/></w:rPr>' : ''}</w:lvl>`
    }).join('')
    const [added] = this.template.fragment(this.template.numbering!, `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="multilevel"/>${levels}</w:abstractNum>`)
    // Schema order: every abstractNum before the first num.
    root.insertBefore(added, kids(root).find((entry) => ['num', 'numIdMacAtCleanup'].includes(entry.localName)) ?? null)
    this.lists.set(key, id)
    return id
  }
  newNum(abstractId: number, level: number, start: number) {
    const root = this.numbering(), id = Math.max(0, ...kids(root, 'num').map((entry) => Number(attr(entry, 'numId')))) + 1
    const [added] = this.template.fragment(this.template.numbering!, `<w:num w:numId="${id}"><w:abstractNumId w:val="${abstractId}"/><w:lvlOverride w:ilvl="${level}"><w:startOverride w:val="${start}"/></w:lvlOverride></w:num>`)
    root.insertBefore(added, kid(root, 'numIdMacAtCleanup') ?? null)
    return id
  }
  sampleLists: Partial<Record<'bullet' | 'number', { numId: number; abstractId: number; style?: string; levels: Set<number> }>> = {}
  // The template's own bullets and numbers: from its sample text, else from List Bullet / List Number.
  learnLists() {
    const root = this.template.numbering?.documentElement
    if (!root) return
    const candidates = [...find(this.template.body, 'p').map((paragraph) => ({ properties: kid(paragraph, 'pPr'), style: val(kid(paragraph, 'pPr'), 'pStyle'), heading: this.template.headingLevel(paragraph) !== undefined })),
      ...['List Bullet', 'List Number'].map((name) => this.template.style(name)).map((style) => ({ properties: undefined, style: attr(style, 'styleId'), heading: false }))]
    for (const { properties, style, heading } of candidates) {
      if (heading) continue
      const numPr = kid(properties, 'numPr') ?? [...this.template.chain(this.template.byId(style))].map((entry) => kid(kid(entry, 'pPr'), 'numPr')).find(Boolean)
      const numId = val(numPr, 'numId'), num = kids(root, 'num').find((entry) => attr(entry, 'numId') === numId), abstractId = val(num, 'abstractNumId')
      const levels = kids(kids(root, 'abstractNum').find((entry) => attr(entry, 'abstractNumId') === abstractId), 'lvl')
      const format = (level: Element) => val(level, 'numFmt') ?? 'decimal', first = levels.find((level) => attr(level, 'ilvl') === '0')
      if (!numId || numId === '0' || !first || Number(val(numPr, 'ilvl') ?? 0) !== 0) continue
      const kind = format(first) === 'bullet' ? 'bullet' : format(first) === 'decimal' && /^[^%]*%1[^%]*$/.test(val(first, 'lvlText') ?? '') ? 'number' : undefined
      if (kind) this.sampleLists[kind] ??= { numId: Number(numId), abstractId: Number(abstractId), style, levels: new Set(kind === 'bullet' ? levels.filter((level) => format(level) === 'bullet').map((level) => Number(attr(level, 'ilvl'))) : [0]) }
    }
  }
  list(items: ListItem[], type: ListType, start: number, level: number, parent?: number): string {
    const sample = type === 'bullet' || type === 'number' ? this.sampleLists[type] : undefined, own = sample?.levels.has(level) ? sample : undefined
    let numId: number
    if (type === 'bullet') {
      if (own) numId = own.numId
      else { const key = 'num:bullet'; if (!this.lists.has(key)) this.lists.set(key, this.newNum(this.ownAbstract('bullet'), 0, 1)); numId = this.lists.get(key)! }
    } else if (type === 'outline' && parent !== undefined) numId = parent
    else numId = this.newNum(own ? own.abstractId : this.ownAbstract(type), level, start)
    const style = own?.style ?? this.template.ensure('List Paragraph', 'paragraph', '<w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr>')
    return items.map((item) => this.paragraph(item.text, { pStyle: element('pStyle', { val: style }), numPr: `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr>` })
      + (item.list ? this.list(item.list, item.type ?? 'bullet', item.start ?? 1, Math.min(level + 1, 8), type === 'outline' ? numId : undefined) : '')).join('')
  }

  // ---- images
  picture(block: Extract<Block, { kind: 'image' }>, context: Context) {
    const align = { align: block.align }
    const bytes = this.word.images.get(block.src) ?? this.word.images.get(`media/${block.src}`) ?? [...this.word.images].find(([name]) => name.split('/').pop() === block.src.split(/[\\/]/).pop())?.[1]
    const missing = (reason: string) => { this.note(`Picture ${block.src} ${reason}. A placeholder line was written instead.`); return this.paragraph(`[Missing picture: ${block.src.replace(/[*\\<[\]]/g, '\\$&')}]`, this.normal(context), align) }
    if (!bytes) return missing('was not found; load the ZIP or add the picture files')
    let media = this.media.get(block.src)
    if (!media) {
      const info = imageInfo(bytes, block.src)
      if (!info) return missing('is not a picture type Word can show (use PNG, JPEG, GIF, BMP, TIFF, EMF or WMF)')
      const path = resolvePath(this.template.main, `media/yaml${this.media.size + 1}.${info.extension}`)
      this.template.zip.file(path, bytes)
      this.template.contentType('Default', info.extension, info.mime)
      this.media.set(block.src, media = { rel: this.template.relationship('image', `/${path}`), width: info.width, height: info.height })
    }
    const ratio = media.width && media.height ? media.height / media.width : 0.625
    let width = block.width ?? (block.height ? block.height / ratio : media.width ? (media.width * 2.54) / 96 : 12), height = block.height ?? width * ratio
    const limit = (context.width / 567) - (context.part ? 0.4 : 0), scale = Math.min(1, limit / width, this.pageHeight / height)
    width *= scale; height *= scale
    const cx = Math.max(1, Math.round(width * 360000)), cy = Math.max(1, Math.round(height * 360000)), id = ++this.drawing, name = escapeXml(block.alt ?? '')
    const inline = `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Picture ${id}" descr="${name}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${media.rel}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline>`
    const properties = this.normal(context)
    // Exact line spacing in a body style would crop the picture to one line.
    properties.spacing = '<w:spacing w:line="240" w:lineRule="auto"/>'
    if (block.align) properties.jc = element('jc', { val: block.align === 'justify' ? 'both' : block.align })
    return `<w:p>${ordered('pPr', properties, PARAGRAPH_ORDER)}<w:r><w:drawing>${inline}</w:drawing></w:r></w:p>`
  }
  pageHeight = 20
  boxed = false
  normal(context: Context): Props {
    return context.part && context.look ? { ...context.look[context.part].paragraph } : this.bodyStyle ? { pStyle: element('pStyle', { val: this.bodyStyle }) } : {}
  }

  // ---- tables
  table(block: Extract<Block, { kind: 'table' }>, context: Context): string {
    let look = this.look
    const named = block.style ? this.template.style(block.style, 'table') : undefined
    if (named && !look.direct) look = this.template.look(`style:${attr(named, 'styleId')}`)
    // Place cells on the grid; a rowspan reserves its columns in the rows below.
    const grid: ({ cell: Cell; span: number; start: boolean } | undefined)[][] = block.rows.map(() => [])
    block.rows.forEach((row, rowIndex) => {
      let column = 0
      for (const cell of row) {
        while (grid[rowIndex][column]) column++
        let span = 1
        while (span < (cell.colspan ?? 1) && !grid[rowIndex][column + span]) span++
        for (let down = 0; down < (cell.rowspan ?? 1) && rowIndex + down < grid.length; down++) for (let across = 0; across < span; across++) grid[rowIndex + down][column + across] = { cell, span: across ? 0 : span, start: down === 0 }
        column += span
      }
    })
    const columns = Math.max(...grid.map((row) => row.length))
    if (columns > 63) throw new Error('A table has more than 63 columns, which Word does not allow.')
    if (block.rows.some((_, index) => Array.from({ length: columns }, (__, column) => grid[index][column]).some((entry) => !entry))) this.note('Some table rows have fewer cells than others; empty cells were added at the end.')
    let widths = block.widths
    if (widths && widths.length !== columns) { this.note(`A table has ${columns} columns but ${widths.length} widths; equal widths were used.`); widths = undefined }
    const total = (widths ?? []).reduce((sum, width) => sum + width, 0)
    const sizes = Array.from({ length: columns }, (_, index) => Math.floor(widths ? (context.width * widths[index]) / total : context.width / columns))
    const headerRows = block.headerRows
    const table: Props = { ...look.table, tblW: element('tblW', { w: sizes.reduce((sum, size) => sum + size, 0), type: 'dxa' }), tblLayout: element('tblLayout', { type: 'fixed' }),
      tblLook: element('tblLook', { val: headerRows ? '0420' : '0400', firstRow: headerRows ? 1 : 0, lastRow: 0, firstColumn: 0, lastColumn: 0, noHBand: 0, noVBand: 1 }) }
    if (block.dir === 'rtl') table.bidiVisual = '<w:bidiVisual/>'
    const rows = block.rows.map((_, rowIndex) => {
      const part = rowIndex < headerRows ? 'header' : 'body'
      const row = part === 'header' ? { ...look.header.row, tblHeader: '<w:tblHeader/>', cantSplit: '<w:cantSplit/>' } : { cantSplit: '<w:cantSplit/>' }
      let cells = ''
      for (let column = 0; column < columns; column++) {
        const entry = grid[rowIndex][column]
        if (entry && !entry.span) continue
        const span = entry?.span ?? 1, width = sizes.slice(column, column + span).reduce((sum, size) => sum + size, 0), cell = entry?.cell ?? { text: '' }
        const properties: Props = { ...look[part].cell, tcW: element('tcW', { w: width, type: 'dxa' }) }
        if (span > 1) properties.gridSpan = element('gridSpan', { val: span })
        if ((cell.rowspan ?? 1) > 1) properties.vMerge = entry!.start ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>'
        if (cell.shade) properties.shd = element('shd', { val: 'clear', color: 'auto', fill: cell.shade })
        const inner: Context = { width: Math.max(300, width - 216), look, part, nested: true }
        const blocks: Block[] = entry && !entry.start ? [] : cell.content ?? (cell.text ?? '').split(/\n{2,}/).map((text) => ({ kind: 'paragraph' as const, text }))
        let content = blocks.map((child) => (child.kind === 'paragraph' ? this.paragraph(child.text, look[part].paragraph, { base: look[part].run, align: child.align ?? cell.align, dir: child.dir, id: child.id }) : this.block(child, inner))).join('')
        // Word requires a cell to end with a paragraph.
        if (!content || blocks[blocks.length - 1]?.kind === 'table') content += this.paragraph('', look[part].paragraph)
        cells += `<w:tc>${ordered('tcPr', properties, CELL_ORDER)}${content}</w:tc>`
      }
      return `<w:tr><w:trPr>${Object.values(row).join('')}</w:trPr>${cells}</w:tr>`
    }).join('')
    return `<w:tbl>${ordered('tblPr', table, TABLE_ORDER)}<w:tblGrid>${sizes.map((size) => element('gridCol', { w: size })).join('')}</w:tblGrid>${rows}</w:tbl>`
  }

  // ---- blocks
  block(block: Block, context: Context): string {
    switch (block.kind) {
      case 'heading': return this.paragraph(block.text, { pStyle: element('pStyle', { val: attr(this.template.headingStyle(block.level), 'styleId')! }) }, { id: block.id })
      case 'paragraph': {
        const style = block.style ? this.template.style(block.style) : undefined
        const base = context.part && context.look ? context.look[context.part].run : undefined
        if (block.style && !style) this.note(`The template has no "${block.style}" style; its normal text style was used.`)
        return this.paragraph(block.text, style ? { pStyle: element('pStyle', { val: attr(style, 'styleId')! }) } : this.normal(context), { ...block, base, caption: /^caption$/i.test(block.style ?? '') })
      }
      case 'list': return this.list(block.items, block.type, block.start ?? 1, 0)
      case 'table': return this.table(block, context)
      case 'image': return this.picture(block, context)
      case 'xml': return block.xml
      case 'code': {
        if (this.boxed && !context.nested) return codeBox(block.text, context.width) + '<w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr></w:p>'
        const style = ['Code', 'Code Block', 'Source Code', 'HTML Preformatted'].map((name) => this.template.style(name)).find(Boolean)
        const lines = block.text.split('\n').map((line) => line.replace(/\t/g, '    '))
        const run: Props = style ? {} : { rFonts: '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>', sz: '<w:sz w:val="18"/>', szCs: '<w:szCs w:val="18"/>', noProof: '<w:noProof/>' }
        return lines.map((line) => `<w:p>${ordered('pPr', style ? { pStyle: element('pStyle', { val: attr(style, 'styleId')! }) } : { shd: '<w:shd w:val="clear" w:color="auto" w:fill="F3F5F4"/>', spacing: '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>', jc: '<w:jc w:val="left"/>' }, PARAGRAPH_ORDER)}<w:r>${ordered('rPr', run, RUN_ORDER)}<w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`).join('') + (style ? '' : '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>')
      }
      case 'toc': {
        const range = /^([1-9])\s*-\s*([1-9])$/.exec(block.value)
        const code = range ? `TOC \\o "${range[1]}-${range[2]}" \\h \\z \\u` : `TOC \\h \\z \\c "${block.value.replace(/["\\]/g, '')}"`
        return `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${escapeXml(code)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t> </w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
      }
      case 'pageBreak': return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
      case 'orientation': return ''
    }
  }
}

const IMAGE_TYPES: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf' }
export function imageInfo(bytes: Uint8Array, name: string): { extension: string; mime: string; width: number; height: number } | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const info = (extension: string, width = 0, height = 0) => ({ extension, mime: IMAGE_TYPES[extension], width, height })
  if (bytes.length > 24 && view.getUint32(0) === 0x89504e47) return info('png', view.getUint32(16), view.getUint32(20))
  if (bytes.length > 10 && view.getUint32(0) === 0x47494638) return info('gif', view.getUint16(6, true), view.getUint16(8, true))
  if (bytes.length > 26 && view.getUint16(0) === 0x424d) return info('bmp', view.getInt32(18, true), Math.abs(view.getInt32(22, true)))
  if (bytes.length > 4 && view.getUint16(0) === 0xffd8) {
    for (let offset = 2; offset + 9 < bytes.length && bytes[offset] === 0xff;) {
      const marker = bytes[offset + 1]
      if (marker === 0xff) { offset++; continue }
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) return info('jpeg', view.getUint16(offset + 7), view.getUint16(offset + 5))
      offset += 2 + view.getUint16(offset + 2)
    }
    return info('jpeg')
  }
  if (bytes.length > 4 && [0x49492a00, 0x4d4d002a].includes(view.getUint32(0))) return info('tiff')
  const extension = /\.(emf|wmf)$/i.exec(name)?.[1].toLowerCase()
  return extension ? info(extension) : undefined
}

// ------------------------------------------------------------ whole document
const CORE_FIELDS: Record<string, string> = { title: 'title', subject: 'subject', author: 'creator', creator: 'creator', keywords: 'keywords', category: 'category', comments: 'description', description: 'description' }

function setTexts(nodes: Element[], value: string) {
  nodes.forEach((node, index) => { node.textContent = index ? '' : value; node.setAttribute('xml:space', 'preserve') })
}

function fillPlaceholders(document: Document, values: Map<string, string>, missing: Set<string>) {
  for (const paragraph of find(document, 'p')) {
    const nodes = texts(paragraph)
    // Word often splits {{title}} over several runs: match on the joined text, write into the first run.
    for (let from = 0; ;) {
      const joined = nodes.map((node) => node.textContent ?? '').join('')
      PLACEHOLDER.lastIndex = from
      const match = PLACEHOLDER.exec(joined)
      if (!match) break
      const value = values.get(normal(match[1]))
      if (value === undefined) { if (normal(match[1]) !== 'content') missing.add(match[1]); from = match.index + match[0].length; continue }
      let offset = 0, written = false
      const end = match.index + match[0].length
      for (const node of nodes) {
        const text = node.textContent ?? '', start = offset
        offset += text.length
        if (offset <= match.index || start >= end) continue
        node.textContent = text.slice(0, Math.max(0, match.index - start)) + (written ? '' : value) + text.slice(Math.max(0, end - start))
        node.setAttribute('xml:space', 'preserve')
        written = true
      }
      from = match.index + value.length
    }
  }
  PLACEHOLDER.lastIndex = 0
  // Content controls bound to the document properties (Word's Title, Subject, Author ... quick parts).
  for (const control of find(document, 'sdt')) {
    const binding = attr(kid(kid(control, 'sdtPr'), 'dataBinding'), 'xpath') ?? '', property = /core-?properties[^]*?:(title|subject|creator|keywords|category|description)\[/i.exec(binding)?.[1]
    const value = property && values.get(normal(property === 'creator' ? 'author' : property === 'description' ? 'comments' : property)), nodes = find(control, 't')
    if (value === undefined || value === '' || !nodes.length) continue
    setTexts(nodes, value)
    kid(kid(control, 'sdtPr'), 'showingPlcHdr')?.remove()
  }
  // TITLE / SUBJECT / DOCPROPERTY fields: refresh the shown value.
  const fieldValue = (code: string) => {
    const match = /^\s*(?:(TITLE|SUBJECT|AUTHOR|KEYWORDS|COMMENTS)\b|DOCPROPERTY\s+(?:"([^"]+)"|(\S+)))/i.exec(code)
    return match ? values.get(normal(match[1] ?? match[2] ?? match[3])) : undefined
  }
  for (const field of find(document, 'fldSimple')) { const value = fieldValue(attr(field, 'instr') ?? ''); if (value) setTexts(find(field, 't'), value) }
  for (const paragraph of find(document, 'p')) {
    let code: string | null = null, shown: Element[] | null = null
    for (const node of [...find(paragraph, '*')].filter((entry) => ['fldChar', 'instrText', 't'].includes(entry.localName))) {
      const type = node.localName === 'fldChar' ? attr(node, 'fldCharType') : undefined
      if (type === 'begin') { code = ''; shown = null }
      else if (type === 'separate') shown = []
      else if (type === 'end') { const value = fieldValue(code ?? ''); if (value && shown?.length) setTexts(shown, value); code = null; shown = null }
      else if (node.localName === 'instrText' && code !== null) code += node.textContent ?? ''
      else if (node.localName === 't') shown?.push(node)
    }
  }
}

// Shows the new headings in every contents list right away; Word adds the page numbers when it updates the fields.
function refreshContents(template: Template): boolean {
  const { document, body } = template
  const paragraphs = find(body, 'p'), shown = (paragraph: Element) => texts(paragraph).map((node) => node.textContent).join('').replace(/\s+/g, ' ').trim()
  const headings = paragraphs.flatMap((paragraph) => { const level = template.headingLevel(paragraph), text = shown(paragraph); return level && text ? [{ level, text }] : [] })
  const captions = paragraphs.filter((paragraph) => find(paragraph, 'instrText').some((node) => /\bSEQ\b/.test(node.textContent ?? '')) || find(paragraph, 'fldSimple').some((node) => /\bSEQ\b/.test(attr(node, 'instr') ?? '')))
  const codeOf = (paragraph: Element) => find(paragraph, 'instrText').map((node) => node.textContent).join('')
  let found = false
  for (const first of paragraphs.filter((paragraph) => /^\s*TOC\b/i.test(codeOf(paragraph).replace(/^[^]*?(?=\bTOC\b)/, '')) && /\bTOC\b/.test(codeOf(paragraph)))) {
    if (!first.parentNode) continue
    found = true
    const code = find(first, 'instrText').map((node) => node.textContent ?? '').join('').match(/\bTOC\b(?:(?!\bPAGEREF\b|\bHYPERLINK\b)[^])*/)?.[0].trim() ?? 'TOC \\o "1-3" \\h \\z \\u'
    // The field may span many paragraphs; find the one that closes it.
    let depth = 0, last: Element | undefined
    const inField = paragraphs.slice(paragraphs.indexOf(first))
    for (const paragraph of inField) {
      for (const mark of find(paragraph, 'fldChar')) depth += { begin: 1, end: -1 }[attr(mark, 'fldCharType') ?? ''] ?? 0
      if (depth <= 0) { last = paragraph; break }
    }
    if (!last) continue
    const range = /\\o\s+"?(\d)\s*-\s*(\d)/i.exec(code), label = /\\[ca]\s+"?([^"\\]+?)"?\s*(?:\\|$)/i.exec(code)?.[1]
    const entries = label ? captions.filter((paragraph) => shown(paragraph).toLowerCase().startsWith(label.toLowerCase())).map((paragraph) => ({ style: 'table of figures', text: shown(paragraph) }))
      : headings.filter(({ level }) => level >= Number(range?.[1] ?? 1) && level <= Number(range?.[2] ?? 3)).map(({ level, text }) => ({ style: `toc ${level}`, text }))
    const open = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${escapeXml(code)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`, close = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    const lines = entries.length ? entries : [{ style: 'toc 1', text: 'No entries yet.' }]
    const xml = lines.map((entry, index) => {
      const style = template.style(entry.style)
      return `<w:p>${style ? `<w:pPr>${element('pStyle', { val: attr(style, 'styleId')! })}</w:pPr>` : ''}${index ? '' : open}<w:r><w:t xml:space="preserve">${escapeXml(entry.text)}</w:t></w:r>${index === lines.length - 1 ? close : ''}</w:p>`
    }).join('')
    const section = kid(kid(last, 'pPr'), 'sectPr')
    const old = inField.slice(0, inField.indexOf(last) + 1)
    first.before(...template.fragment(document, xml))
    old.forEach((paragraph) => { if (paragraph === last && section) { kids(paragraph).filter((child) => child.localName !== 'pPr').forEach((child) => child.remove()) } else paragraph.remove() })
  }
  return found
}

function setProperties(core: Document | undefined, custom: Document | undefined, word: WordDocument) {
  const DC = 'http://purl.org/dc/elements/1.1/', CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
  const entries = Object.entries({ ...word.fields, title: word.title })
  for (const [name, value] of entries) {
    const property = CORE_FIELDS[normal(name)]
    if (property && core && value) {
      const existing = kids(core.documentElement, property)[0], dublin = !['keywords', 'category'].includes(property)
      const node = existing ?? core.createElementNS(dublin ? DC : CP, `${dublin ? 'dc' : 'cp'}:${property}`)
      node.textContent = value
      if (!existing) core.documentElement.append(node)
    }
    const own = custom && kids(custom.documentElement).find((entry) => normal(entry.getAttribute('name') ?? '') === normal(name)), holder = kids(own)[0]
    if (holder && /^(?:lpwstr|lpstr|bstr)$/.test(holder.localName)) holder.textContent = value
  }
}

const TYPED_NUMBER = /^\d+(?:\.\d+)*[.)]?\s+(?=\S)/

export async function renderWord(word: WordDocument, templateBytes: ArrayBuffer | Uint8Array | null, templateName: string, options: RenderOptions): Promise<{ bytes: Uint8Array<ArrayBuffer>; notices: string[] }> {
  const fixed = !templateBytes
  if (fixed) word = { ...word, frontMatter: word.frontMatter.filter((block) => !['toc', 'pageBreak'].includes(block.kind) && !(block.kind === 'paragraph' && /^(?:title|toc heading)$/i.test(block.style ?? ''))) }
  if (fixed && word.frontMatter.length) word.frontMatter.push({ kind: 'pageBreak' })
  const field = (name: string) => Object.entries(word.fields).find(([key]) => normal(key) === name)?.[1] ?? ''
  const today = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' })
  const template = await Template.open(templateBytes ?? await builtinTemplate({
    title: word.title || 'Document', version: field('version'), classification: field('classification') || CLASSIFICATION,
    contents: !word.cover && word.content.filter((block) => block.kind === 'heading').length > 2,
    label: field('coverlabel') || word.cover?.label, module: word.cover?.module, text: field('covertext') || (word.cover?.text ?? field('subject')),
    rows: word.cover?.rows.map(([name, value]) => [name, value || today]) ?? [['Author', field('author')], ['Date', today]],
  }), templateName)
  const { document, body, zip } = template
  const plan = template.plan(options.placement)
  const hasCover = plan.kept.some((block) => find(block, 't').some((node) => node.textContent?.trim()))
  const includeFront = options.frontMatter ?? (fixed || !hasCover)
  if (word.frontMatter.length && !includeFront) template.notices.add(`The template's own cover was used, so the ${word.frontMatter.length} block(s) before the first heading (front_matter or change log) were not added.`)
  const blocks = structuredClone([...(includeFront ? word.frontMatter : []), ...word.content]) as Block[]

  const writer = new Writer(template, word, options.tableLook, blocks)
  writer.learnLists()
  writer.boxed = fixed

  // The template's body text may use its own style instead of Normal.
  const counts = new Map<string, number>()
  for (const paragraph of plan.remove.filter((block) => block.localName === 'p')) {
    const id = val(kid(paragraph, 'pPr'), 'pStyle') ?? '', name = val(template.byId(id), 'name') ?? ''
    if (!texts(paragraph).some((node) => node.textContent?.trim()) || CONTENT.test(paragraph.textContent ?? '') || template.headingLevel(paragraph) || kid(kid(paragraph, 'pPr'), 'numPr') || /^(?:list|toc|caption|title|subtitle|quote|intense|html|code)/i.test(name)) continue
    counts.set(id, (counts.get(id) ?? 0) + 1)
  }
  writer.bodyStyle = [...counts].sort((left, right) => right[1] - left[1])[0]?.[0] || undefined

  // Typed heading numbers would double up with a template that numbers headings itself.
  const headings = blocks.filter((block): block is Extract<Block, { kind: 'heading' }> => block.kind === 'heading')
  const automatic = [...template.chain(template.style('heading 1'))].some((style) => { const id = val(kid(kid(style, 'pPr'), 'numPr'), 'numId'); return id !== undefined && id !== '0' })
  const typed = headings.filter((heading) => TYPED_NUMBER.test(heading.text))
  if (automatic && typed.length > 1 && typed.length > headings.length / 2) {
    for (const heading of typed) heading.text = heading.text.replace(TYPED_NUMBER, '')
    template.notices.add('The template numbers its headings, so the typed numbers were removed from the heading text.')
  }

  // The section that holds the insertion point supplies the page size, margins, header and footer.
  const sectionOf = (block: Element) => (block.localName === 'sectPr' ? block : kid(kid(block, 'pPr'), 'sectPr'))
  const all = kids(body), from = plan.before ? all.indexOf(plan.before) : options.placement === 'replace' ? 0 : all.length - 1
  const final = kid(body, 'sectPr'), governing = all.slice(Math.max(0, from)).map(sectionOf).find(Boolean) ?? final
  const section = governing ? governing.cloneNode(true) as Element : template.fragment(document, '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')[0]
  const size = kid(section, 'pgSz') ?? section.appendChild(template.fragment(document, '<w:pgSz w:w="11906" w:h="16838"/>')[0])
  const isLandscape = (element: Element) => Number(attr(element, 'w')) > Number(attr(element, 'h'))
  const home = isLandscape(size) ? 'landscape' : 'portrait'
  const sectionFor = (orientation: string, first: boolean) => {
    const copy = section.cloneNode(true) as Element, page = kid(copy, 'pgSz')!
    if (orientation !== home) {
      const [width, height] = [attr(page, 'w')!, attr(page, 'h')!]
      page.setAttributeNS(W, 'w:w', height); page.setAttributeNS(W, 'w:h', width)
      if (orientation === 'landscape') page.setAttributeNS(W, 'w:orient', 'landscape')
      else page.removeAttributeNS(W, 'orient')
    }
    if (!first) { kid(copy, 'titlePg')?.remove(); kid(copy, 'pgNumType')?.removeAttributeNS(W, 'start'); kid(copy, 'type')?.remove() }
    return copy
  }
  const contextFor = (orientation: string): Context => {
    const copy = sectionFor(orientation, true), page = kid(copy, 'pgSz'), margins = kid(copy, 'pgMar'), number = (name: string, fallback: number) => { const value = Number(attr(margins, name)); return Number.isFinite(value) ? Math.abs(value) : fallback }
    writer.pageHeight = Math.max(3, (Number(attr(page, 'h')) - number('top', 1440) - number('bottom', 1440)) / 567 - 1)
    return { width: Math.max(1500, Number(attr(page, 'w')) - number('left', 1440) - number('right', 1440) - number('gutter', 0)), nested: false }
  }

  // ---- write the content
  let current = home, firstSection = true, filled = plan.kept.length > 0 && !(plan.kept.length && sectionOf(plan.kept[plan.kept.length - 1])), previousTable = false
  let context = contextFor(current), xml = ''
  const breaksBefore = (level: number) => [...template.chain(template.headingStyle(level))].map((style) => on(kid(style, 'pPr'), 'pageBreakBefore')).find((value) => value !== undefined) === true
  if (options.placement === 'append' && filled && !(blocks[0]?.kind === 'heading' && breaksBefore(blocks[0].level))) xml += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
  blocks.forEach((block, index) => {
    const next = blocks[index + 1]
    if (block.kind === 'orientation') {
      if (block.value !== current) {
        if (filled) { xml += `<w:p><w:pPr>${copyXml(sectionFor(current, firstSection))}</w:pPr></w:p>`; firstSection = false }
        current = block.value; context = contextFor(current); filled = false
      }
      previousTable = false
      return
    }
    if (block.kind === 'pageBreak' && (!filled || (next?.kind === 'heading' && breaksBefore(next.level)))) return
    // Two tables in a row would merge into one.
    if (block.kind === 'table' && previousTable) xml += '<w:p/>'
    xml += writer.block(block, context)
    previousTable = block.kind === 'table'
    filled = true
  })
  if (previousTable) xml += '<w:p/>'
  const nodes = template.fragment(document, xml), trailing = plan.before && options.placement === 'auto' && template.marker() === plan.before && all.slice(from + 1).some((block) => block.localName !== 'sectPr' && hasContent(block))
  const spot = plan.before ?? kid(body, 'sectPr') ?? null
  for (const node of nodes) body.insertBefore(node, spot)
  if (trailing && current !== home) body.insertBefore(template.fragment(document, `<w:p><w:pPr>${copyXml(sectionFor(current, firstSection))}</w:pPr></w:p>`)[0], plan.before)
  const isMarker = plan.before !== null && plan.remove.length === 1 && template.marker() === plan.before
  plan.remove.forEach((block) => block.remove())
  if (!isMarker || (!trailing && governing === final)) { kid(body, 'sectPr')?.remove(); body.append(sectionFor(current, firstSection)) }

  // ---- fields, contents and properties
  const packageRels = [...(await readRels(zip, '')).values()], paths = (type: string) => packageRels.find((rel) => rel.type === type)?.target
  const values = new Map(Object.entries({ date: new Date().toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' }), ...word.fields, title: word.title }).map(([name, value]) => [normal(name), value]))
  const missing = new Set<string>()
  // Only the template's own text holds placeholders: a {{name}} written in the content stays as typed.
  const placed = document.createElementNS(W, 'w:p')
  if (nodes.length) { nodes[0].before(placed); nodes.forEach((node) => node.remove()) }
  const cover = plan.kept.flatMap((block) => (block.localName === 'p' ? [block] : find(block, 'p'))).filter((paragraph) => val(template.byId(val(kid(paragraph, 'pPr'), 'pStyle')), 'name')?.toLowerCase() === 'title' && texts(paragraph).some((node) => node.textContent?.trim()))
  const bound = [document, ...await headerParts(template)].some((part) => find(part, 't').length > 0 && (/\{\{\s*title\s*\}\}/i.test(part.documentElement.textContent ?? '') || find(part, 'dataBinding').some((binding) => /:title\[/i.test(attr(binding, 'xpath') ?? ''))))
  if (cover.length === 1 && !bound && word.title) { setTexts(texts(cover[0]), word.title); template.notices.add('The title on the template\'s cover was replaced with the title from the YAML.') }
  for (const part of [document, ...await headerParts(template)]) fillPlaceholders(part, values, missing)
  if (nodes.length) { placed.before(...nodes) }
  placed.remove()
  for (const name of missing) template.notices.add(`The template asks for {{${name}}}; add "${name}: ..." under fields in the YAML.`)

  const contents = refreshContents(template), pages = find(body, 'instrText').some((node) => /\bPAGEREF\b/.test(node.textContent ?? ''))
  if (contents || pages) {
    const path = [...(await readRels(zip, template.main)).values()].find((rel) => rel.type === 'settings')?.target
    const settings = path ? await readPart(zip, path) : template.addPart('settings.xml', 'settings', `<w:settings xmlns:w="${W}"/>`).document
    if (settings && !kid(settings.documentElement, 'updateFields')) {
      const after = ['hdrShapeDefaults', 'footnotePr', 'endnotePr', 'compat', 'docVars', 'rsids', 'mathPr', 'attachedSchema', 'themeFontLang', 'clrSchemeMapping', 'doNotIncludeSubdocsInStats', 'doNotAutoCompressPictures', 'forceUpgrade', 'captions', 'readModeInkLockDown', 'smartTagType', 'schemaLibrary', 'shapeDefaults', 'doNotEmbedSmartTags', 'decimalSymbol', 'listSeparator', 'docId', 'chartTrackingRefBased']
      settings.documentElement.insertBefore(template.fragment(settings, '<w:updateFields w:val="true"/>')[0], kids(settings.documentElement).find((entry) => after.includes(entry.localName)) ?? null)
      if (path) template.changed.set(path, settings)
    }
    template.notices.add('When Word asks to update the fields in this document, choose Yes: that fills in the page numbers.')
  }
  const corePath = paths('core-properties'), customPath = paths('custom-properties')
  const core = await readPart(zip, corePath), custom = await readPart(zip, customPath)
  setProperties(core, custom, word)
  if (core) template.changed.set(corePath!, core)
  if (custom) template.changed.set(customPath!, custom)

  // ---- save
  template.contentType('Override', `/${template.main}`, `${OFFICE}.document.main+xml`)
  for (const [path, part] of template.changed) zip.file(path, serializePart(part))
  zip.file(template.main, serializePart(document))
  zip.file(template.stylesPath, serializePart(template.styles))
  if (template.numbering && template.numberingPath) zip.file(template.numberingPath, serializePart(template.numbering))
  zip.file(relsPath(template.main), serializePart(template.rels))
  zip.file('[Content_Types].xml', serializePart(template.types))
  // Word files hold no folder entries; some cloud editors reject them.
  for (const [name, entry] of Object.entries(zip.files)) if (entry.dir) delete zip.files[name]
  return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }) as Uint8Array<ArrayBuffer>, notices: [...template.notices] }
}
