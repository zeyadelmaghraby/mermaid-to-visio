// Word (.docx) -> document model. Everything is matched by local name, so Strict and Transitional files both work.
import type JSZip from 'jszip'
import { formatInline, mergeRuns, plainText, type Run } from './inline'
import type { Align, Block, Cell, Direction, ListItem, ListType, WordDocument } from './model'
import { attr, find, kid, kids, on, openWord, readPart, readRels, val, type Rel } from './xml'

export interface ReadOptions { keepColors: boolean }
export interface ReadResult { document: WordDocument; notices: string[] }

const MONO = /consolas|courier|cascadia|lucida console|menlo|monaco|monospace|source code|fira code|jetbrains/i
const SYMBOLS: Record<string, string> = { F0FC: '✓', F0FB: '✗', F0FE: '☑', F0A8: '☐', F06F: '☐', F0A7: '▪', F0B7: '•', F0E0: '→', F0DF: '←', F0D8: '➢', F076: '❖' }
const RTL_TEXT = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/
export const firstDirection = (text: string): Direction => {
  const strong = /[A-Za-z\u00C0-\u024F\u0370-\u058F\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/.exec(text)?.[0]
  return strong && RTL_TEXT.test(strong) ? 'rtl' : 'ltr'
}
const centimetres = (value: number) => Math.max(0.01, Math.round(value * 100) / 100)
const channels = (color: string) => [0, 2, 4].map((offset) => parseInt(color.slice(offset, offset + 2), 16))

interface StyleInfo { name: string; element: Element; basedOn?: string }
interface Level { type: ListType | 'none'; start: number }
interface ListMark { level: number; type: ListType; number: number }
type Piece = { runs: Run[]; mono: boolean } | { block: Block }
interface Field { code: string; result: boolean; toc?: boolean; link?: string }

class WordReader {
  notices = new Map<string, number>()
  images = new Map<string, Uint8Array>()
  styles = new Map<string, StyleInfo>()
  levels = new Map<string, Level[]>()          // numId -> levels
  abstracts = new Map<string, string>()        // numId -> abstractNumId
  restarts = new Map<string, Map<number, number>>()
  seen = new Set<string>()
  counters = new Map<string, number[]>()
  anchors = new Set<string>()
  notes = { footnote: new Map<string, Element>(), endnote: new Map<string, Element>() }
  fields: Field[] = []
  zip: JSZip; main: string; rels: Map<string, Rel>; options: ReadOptions
  constructor(zip: JSZip, main: string, rels: Map<string, Rel>, options: ReadOptions) { this.zip = zip; this.main = main; this.rels = rels; this.options = options }

  note(message: string) { this.notices.set(message, (this.notices.get(message) ?? 0) + 1) }
  part = (type: string) => readPart(this.zip, [...this.rels.values()].find((rel) => rel.type === type)?.target)

  async load(body: Element) {
    const styles = await this.part('styles')
    for (const element of styles ? find(styles, 'style') : []) {
      this.styles.set(attr(element, 'styleId') ?? '', { name: val(element, 'name') ?? '', element, basedOn: val(element, 'basedOn') })
    }
    await this.loadNumbering()
    for (const type of ['footnote', 'endnote'] as const) {
      const part = await this.part(`${type}s`)
      for (const element of part ? kids(part.documentElement, type) : []) this.notes[type].set(attr(element, 'id') ?? '', element)
    }
    for (const link of find(body, 'hyperlink')) {
      const anchor = attr(link, 'anchor')
      if (anchor && !anchor.startsWith('_Toc')) this.anchors.add(anchor)
    }
    // Load every picture the body can refer to; unused ones are dropped at the end.
    for (const rel of this.rels.values()) {
      const file = rel.type === 'image' && !rel.external ? this.zip.file(rel.target) : null
      if (file) this.media.set(rel.id, { name: `media/${rel.target.split('/').pop()}`, bytes: await file.async('uint8array') })
    }
  }
  media = new Map<string, { name: string; bytes: Uint8Array }>()

  async loadNumbering() {
    const part = await this.part('numbering')
    if (!part) return
    const abstracts = new Map(kids(part.documentElement, 'abstractNum').map((element) => [attr(element, 'abstractNumId') ?? '', element]))
    const nums = kids(part.documentElement, 'num')
    const read = (element: Element | undefined): Level[] => {
      const levels: Level[] = []
      for (const level of kids(element, 'lvl')) {
        const format = val(level, 'numFmt') ?? 'decimal', text = val(level, 'lvlText') ?? ''
        const type = ({ bullet: 'bullet', none: 'none', lowerLetter: 'letter', upperLetter: 'upper-letter', lowerRoman: 'roman', upperRoman: 'upper-roman' } as Record<string, Level['type']>)[format]
          ?? ((text.match(/%\d/g) ?? []).length > 1 ? 'outline' : 'number')
        // A blank bullet only indents a paragraph.
        levels[Number(attr(level, 'ilvl'))] = { type: type === 'bullet' && !text.trim() && !kid(level, 'lvlPicBulletId') ? 'none' : type, start: Number(val(level, 'start') ?? 1) }
      }
      // "1." with "1.1" below it is one outline list.
      if (levels[0]?.type === 'number' && levels[1]?.type === 'outline') levels[0].type = 'outline'
      return levels
    }
    for (const num of nums) {
      const id = attr(num, 'numId') ?? ''
      let abstractId = val(num, 'abstractNumId') ?? ''
      const linked = val(abstracts.get(abstractId), 'numStyleLink')
      if (linked) abstractId = val(nums.find((entry) => attr(entry, 'numId') === val(kid(kid(this.styles.get(linked)?.element, 'pPr'), 'numPr'), 'numId')), 'abstractNumId') ?? abstractId
      const levels = read(abstracts.get(abstractId)), restarts = new Map<number, number>()
      for (const override of kids(num, 'lvlOverride')) {
        const start = val(override, 'startOverride')
        if (start !== undefined) restarts.set(Number(attr(override, 'ilvl')), Number(start))
        const level = read(override)[Number(attr(override, 'ilvl'))]
        if (level) levels[Number(attr(override, 'ilvl'))] = level
      }
      this.levels.set(id, levels); this.abstracts.set(id, abstractId); this.restarts.set(id, restarts)
    }
  }

  *chain(id: string | undefined): Generator<StyleInfo> {
    const seen = new Set<string>()
    for (let style = this.styles.get(id ?? ''); style && !seen.has(style.name); style = this.styles.get(style.basedOn ?? '')) { seen.add(style.name); yield style }
  }
  styleName = (properties: Element | undefined) => this.styles.get(val(properties, 'pStyle') ?? '')?.name ?? ''

  headingLevel(properties: Element | undefined): number | undefined {
    const direct = val(properties, 'outlineLvl')
    if (direct !== undefined) return Number(direct) < 9 ? Number(direct) + 1 : undefined
    for (const style of this.chain(val(properties, 'pStyle'))) {
      const match = /^heading ([1-9])$/i.exec(style.name)
      if (match) return Number(match[1])
      const outline = val(kid(style.element, 'pPr'), 'outlineLvl')
      if (outline !== undefined) return Number(outline) < 9 ? Number(outline) + 1 : undefined
    }
    return undefined
  }

  listMark(properties: Element | undefined): ListMark | undefined {
    const direct = kid(properties, 'numPr')
    let numId = val(direct, 'numId'), level = val(direct, 'ilvl'), deeper = 0
    if (numId === undefined) for (const style of this.chain(val(properties, 'pStyle'))) {
      const numPr = kid(kid(style.element, 'pPr'), 'numPr')
      numId = val(numPr, 'numId')
      if (numId === undefined) continue
      level ??= val(numPr, 'ilvl')
      // "List Bullet 2" is a second-level bullet although it is level 0 of its own list.
      deeper = Number(/^list (?:bullet|number) ([2-5])$/i.exec(style.name)?.[1] ?? 1) - 1
      break
    }
    if (numId === undefined || numId === '0') return undefined
    const depth = Math.min(Number(level ?? 0), 8), info = this.levels.get(numId)?.[depth]
    if (!info || info.type === 'none') return undefined
    // Word counts per abstract list; a list instance with a start override restarts it once.
    const key = this.abstracts.get(numId)!
    const counters = this.counters.get(key) ?? []
    if (!this.seen.has(numId)) {
      this.seen.add(numId)
      for (const [at, start] of this.restarts.get(numId)!) { counters.length = Math.min(counters.length, at); counters[at] = start - 1 }
    }
    counters[depth] = (counters[depth] ?? info.start - 1) + 1
    counters.length = depth + 1
    this.counters.set(key, counters)
    return { level: depth + deeper, type: info.type, number: counters[depth] }
  }

  // --------------------------------------------------------------- runs
  runStyle(run: Element, plain: boolean): { style: Omit<Run, 'text'>; mono: boolean; hidden: boolean } {
    const properties = kid(run, 'rPr'), sources = [properties, ...[...this.chain(val(properties, 'rStyle'))].map((style) => kid(style.element, 'rPr'))]
    const first = <Value>(read: (source: Element | undefined) => Value | undefined) => { for (const source of sources) { const value = read(source); if (value !== undefined) return value } return undefined }
    const style: Omit<Run, 'text'> = {}
    if (!plain && first((source) => on(source, 'b'))) style.b = true
    if (first((source) => on(source, 'i'))) style.i = true
    if (!plain && first((source) => val(source, 'u')) !== undefined && first((source) => val(source, 'u')) !== 'none') style.u = true
    if (first((source) => on(source, 'strike') ?? on(source, 'dstrike'))) style.s = true
    const position = first((source) => val(source, 'vertAlign'))
    if (position === 'superscript') style.sup = true
    if (position === 'subscript') style.sub = true
    if (!plain && this.options.keepColors) {
      const color = first((source) => val(source, 'color'))?.toUpperCase()
      if (color && /^[0-9A-F]{6}$/.test(color)) {
        const [red, green, blue] = channels(color)
        const darkGrey = Math.max(red, green, blue) < 0x70 && Math.max(red, green, blue) - Math.min(red, green, blue) < 0x10
        if (!darkGrey) style.color = color
      }
      const mark = val(properties, 'highlight')
      if (mark && mark !== 'none') style.mark = mark
    }
    const font = first((source) => attr(kid(source, 'rFonts'), 'ascii'))
    return { style, mono: font !== undefined && MONO.test(font), hidden: first((source) => on(source, 'vanish')) === true }
  }

  paragraph(paragraph: Element, plain: boolean): Piece[] {
    const pieces: Piece[] = [], styleMono = [...this.chain(val(kid(paragraph, 'pPr'), 'pStyle'))].some((style) => MONO.test(attr(kid(kid(style.element, 'rPr'), 'rFonts'), 'ascii') ?? '') || /\bcode\b|preformatted/i.test(style.name))
    const add = (run: Run, mono: boolean) => {
      if (!run.text) return
      let last = pieces[pieces.length - 1]
      if (!last || !('runs' in last)) pieces.push(last = { runs: [], mono: true })
      last.runs.push(run)
      if (run.text.trim() && !mono && !styleMono) last.mono = false
    }
    const skipping = () => this.fields.some((field) => !field.result || field.toc)
    const walk = (parent: Element, link?: string) => {
      for (const node of kids(parent)) {
        switch (node.localName) {
          case 'r': runContent(node, link); break
          case 'hyperlink': {
            const rel = this.rels.get(node.getAttribute('r:id') ?? ''), anchor = attr(node, 'anchor')
            const target = rel ? `${rel.target}${anchor ? `#${anchor}` : ''}` : anchor ? `#${anchor}` : undefined
            walk(node, target && !/^\s*(?:javascript|vbscript|data):/i.test(target) ? target : undefined)
            break
          }
          case 'fldSimple': walk(node, link ?? this.fieldLink(attr(node, 'instr') ?? '')); break
          case 'ins': case 'moveTo': this.note('Tracked changes were accepted.'); walk(node, link); break
          case 'del': case 'moveFrom': this.note('Tracked changes were accepted.'); break
          case 'oMath': case 'oMathPara':
            this.note('Equations were converted to plain text; check them.')
            if (!skipping()) add({ text: find(node, 't').map((text) => text.textContent ?? '').join(''), link }, false)
            break
          case 'sdt': walk(kid(node, 'sdtContent') ?? node, link); break
          case 'smartTag': case 'customXml': case 'dir': case 'bdo': walk(node, link); break
        }
      }
    }
    const runContent = (run: Element, link?: string) => {
      const { style, mono, hidden } = this.runStyle(run, plain)
      const field = [...this.fields].reverse().find((entry) => entry.link)
      const target = link ?? field?.link
      if (target) { delete style.u; delete style.color }
      const text = (value: string) => { if (!skipping() && !hidden) add({ ...style, text: value, ...(target ? { link: target } : {}) }, mono) }
      const content = (nodes: Element[]) => {
        for (const node of nodes) {
          switch (node.localName) {
            case 't': text(node.textContent ?? ''); break
            case 'tab': case 'ptab': text('\t'); break
            case 'cr': text('\n'); break
            case 'br':
              if (attr(node, 'type') === 'page') { if (!skipping()) pieces.push({ block: { kind: 'pageBreak' } }) } else if (attr(node, 'type') !== 'column') text('\n')
              break
            case 'noBreakHyphen': text('\u2011'); break
            case 'sym': {
              const code = (attr(node, 'char') ?? '').toUpperCase()
              if (SYMBOLS[code]) text(SYMBOLS[code])
              else { this.note('A symbol-font character was not recognised and appears as □.'); text('□') }
              break
            }
            case 'fldChar': this.fieldChar(attr(node, 'fldCharType') ?? '', (block) => pieces.push({ block })); break
            case 'instrText': { const open = this.fields[this.fields.length - 1]; if (open && !open.result) open.code += node.textContent ?? ''; break }
            case 'footnoteReference': case 'endnoteReference': {
              const source = this.notes[node.localName === 'footnoteReference' ? 'footnote' : 'endnote'].get(attr(node, 'id') ?? '')
              const words = source ? kids(source, 'p').map((entry) => find(entry, 't').map((part) => part.textContent ?? '').join('')).join(' ').trim() : ''
              if (words && !skipping()) { add({ text: ` [Note: ${words}]` }, false); this.note('Footnotes were placed in the text as [Note: ...].') }
              break
            }
            case 'AlternateContent': content(kids(kid(node, 'Choice') ?? kid(node, 'Fallback'))); break
            case 'drawing': case 'pict': case 'object': if (!skipping()) for (const block of this.drawing(node)) pieces.push({ block }); break
          }
        }
      }
      content(kids(run))
    }
    walk(paragraph)
    return pieces.map((piece) => ('runs' in piece ? { ...piece, runs: mergeRuns(piece.runs) } : piece))
  }

  fieldLink(code: string) {
    const match = /^\s*HYPERLINK\s+(?:(\\l)\s+)?"([^"]+)"(?:\s+\\l\s+"([^"]+)")?/i.exec(code)
    if (!match || /^\s*(?:javascript|vbscript|data):/i.test(match[2])) return undefined
    return match[1] ? `#${match[2]}` : `${match[2]}${match[3] ? `#${match[3]}` : ''}`
  }
  fieldChar(type: string, emit: (block: Block) => void) {
    const open = this.fields[this.fields.length - 1]
    if (type === 'begin') this.fields.push({ code: '', result: false })
    else if (type === 'separate' && open) {
      open.result = true
      open.link = this.fieldLink(open.code)
      if (/^\s*TOC\b/i.test(open.code)) {
        open.toc = true
        const label = /\\[ca]\s+"?([^"\\]+?)"?\s*(?:\\|$)/i.exec(open.code)?.[1], range = /\\o\s+"?(\d)\s*-\s*(\d)/i.exec(open.code)
        emit({ kind: 'toc', value: label ?? (range ? `${range[1]}-${range[2]}` : '1-3') })
      }
    } else if (type === 'end') this.fields.pop()
  }

  // ------------------------------------------------- pictures and shapes
  drawing(node: Element): Block[] {
    const blocks: Block[] = []
    const frame = kids(node).find((child) => child.localName === 'inline' || child.localName === 'anchor')
    const extent = kid(frame, 'extent'), description = kid(frame, 'docPr')
    const alt = (description?.getAttribute('descr') || description?.getAttribute('title')) ?? undefined
    const insideText = (element: Element) => { for (let up = element.parentElement; up && up !== node; up = up.parentElement) if (up.localName === 'txbxContent') return true; return false }
    const picture = (id: string, width?: number, height?: number) => {
      const media = this.media.get(id)
      if (!media) { this.note('A linked or missing picture was left out.'); return }
      this.images.set(media.name, media.bytes)
      blocks.push({ kind: 'image', src: media.name, ...(width && height ? { width: centimetres(width), height: centimetres(height) } : {}), ...(alt ? { alt } : {}) })
    }
    const blips = find(node, 'blip').filter((blip) => !insideText(blip) && blip.getAttribute('r:embed'))
    for (const blip of blips) {
      const own = blips.length > 1 ? find(blip.parentElement!.parentElement!, 'ext').find((element) => element.hasAttribute('cx')) : undefined
      const cropped = kid(blip.parentElement!, 'srcRect')
      const crop = cropped && ['l', 't', 'r', 'b'].some((side) => Number(cropped.getAttribute(side) ?? 0))
      if (crop) this.note('A cropped picture is shown uncropped.')
      const width = Number((own ?? extent)?.getAttribute('cx')) / 360000, height = Number((own ?? extent)?.getAttribute('cy')) / 360000
      picture(blip.getAttribute('r:embed')!, width || undefined, crop ? undefined : height || undefined)
      if (crop && width) (blocks[blocks.length - 1] as Extract<Block, { kind: 'image' }>).width = centimetres(width)
    }
    for (const data of find(node, 'imagedata').filter((element) => !insideText(element))) {
      const css = data.parentElement?.getAttribute('style') ?? ''
      const size = (name: string) => { const match = new RegExp(`(?:^|;)\\s*${name}:\\s*([\\d.]+)(pt|in|cm|mm)`).exec(css); return match ? Number(match[1]) * { pt: 2.54 / 72, in: 2.54, cm: 1, mm: 0.1 }[match[2]]! : undefined }
      picture(data.getAttribute('r:id') ?? '', size('width'), size('height'))
    }
    if (node.localName === 'object') this.note('An embedded object (for example Visio or Excel) was kept as a picture only.')
    const boxes = find(node, 'txbxContent').filter((box) => !insideText(box))
    if (boxes.length) {
      this.note('Text from a text box was moved into the document flow.')
      const outer = this.fields
      this.fields = []
      for (const box of boxes) blocks.push(...this.blocks(box))
      this.fields = outer
    }
    if (!blocks.length) this.note(find(node, 'graphicData').some((data) => /chart|diagram/.test(data.getAttribute('uri') ?? '')) ? 'A chart or SmartArt graphic was left out. Paste it into Word as a picture to keep it.' : 'A drawn shape without text was left out.')
    return blocks
  }

  // ------------------------------------------------------------- blocks
  *children(parent: Element): Generator<Element> {
    for (const node of kids(parent)) {
      if (['sdt', 'sdtContent', 'smartTag', 'customXml', 'ins', 'moveTo'].includes(node.localName)) yield* this.children(node)
      else if (['p', 'tbl', 'tr', 'tc', 'sectPr', 'altChunk'].includes(node.localName)) yield node
      else if (node.localName === 'AlternateContent') yield* this.children(kid(node, 'Choice') ?? kid(node, 'Fallback') ?? node)
    }
  }

  blocks(parent: Element, plain = false, inCell = false): Block[] {
    const result: Block[] = [], entries: { mark: ListMark; text: string }[] = []
    const nodes = [...this.children(parent)]
    const landscape = (section: Element | undefined) => { const size = kid(section, 'pgSz'); return size ? Number(attr(size, 'w')) > Number(attr(size, 'h')) : false }
    const sections = inCell || parent.localName !== 'body' ? [] : nodes.flatMap((node) => (node.localName === 'sectPr' ? [node] : kid(kid(node, 'pPr'), 'sectPr') ?? []))
    let section = 0, code: string[] | null = null
    const flushList = () => { if (entries.length) result.push(...buildLists(entries.splice(0))) }
    const flushCode = () => { if (code) { while (code.length && !code[code.length - 1].trim()) code.pop(); result.push({ kind: 'code', text: code.join('\n') }) } code = null }
    const push = (block: Block) => { flushList(); flushCode(); result.push(block) }
    if (landscape(sections[0])) result.push({ kind: 'orientation', value: 'landscape' })
    for (const node of nodes) {
      if (node.localName === 'tbl') { push(this.table(node)); continue }
      if (node.localName === 'altChunk') { this.note('Content inserted from another file could not be read.'); continue }
      if (node.localName !== 'p') continue
      const properties = kid(node, 'pPr'), heading = inCell ? undefined : this.headingLevel(properties), name = this.styleName(properties)
      if (on(kid(properties, 'rPr'), 'del') !== undefined) this.note('Tracked changes were accepted.')
      const pieces = this.paragraph(node, plain || heading !== undefined)
      if (on(properties, 'pageBreakBefore')) push({ kind: 'pageBreak' })
      const id = [...find(node, 'bookmarkStart')].map((mark) => attr(mark, 'name') ?? '').find((mark) => this.anchors.has(mark))
      const hasText = pieces.some((piece) => 'runs' in piece && piece.runs.some((run) => run.text.trim()))
      const mark = heading === undefined && hasText ? this.listMark(properties) : undefined
      if (!pieces.length && code) (code as string[]).push('')
      let first = true
      for (const piece of pieces) {
        if ('block' in piece) {
          if (piece.block.kind === 'image') { const align = this.align(properties, 'ltr'); if (align) piece.block.align = align }
          push(piece.block)
          continue
        }
        const plainValue = piece.runs.map((run) => run.text).join('')
        if (!plainValue.trim()) continue
        const text = formatInline(piece.runs).replace(/^[^\S\t]+|\s+$/g, '')
        if (heading !== undefined) { push({ kind: 'heading', text: text.replace(/\s+/g, ' ').trim(), level: heading, ...(id && first ? { id } : {}) }); first = false; continue }
        if (mark && first) { flushCode(); entries.push({ mark, text: text.trim() }); first = false; continue }
        if (piece.mono && !inCell) { flushList(); (code ??= []).push(...plainValue.replace(/\s+$/, '').split('\n')); continue }
        const natural = firstDirection(plainValue), value = on(properties, 'bidi')
        // Only an explicit setting that differs from the text's own direction needs to be recorded.
        const dir = value === undefined ? undefined : value ? 'rtl' : 'ltr'
        const align = this.align(properties, dir ?? 'ltr')
        const custom = name && !/^(?:normal|body text.*|list paragraph|no spacing|normal \(web\)|default|list (?:bullet|number|continue).*)$/i.test(name) && !inCell ? name : undefined
        push({ kind: 'paragraph', text, ...(custom ? { style: custom } : {}), ...(align ? { align } : {}), ...(dir && dir !== natural ? { dir } : {}), ...(id && first ? { id } : {}) })
        first = false
      }
      const ending = parent.localName === 'body' && !inCell ? kid(properties, 'sectPr') : undefined
      if (ending) {
        const now = landscape(sections[section]), next = landscape(sections[++section])
        const type = val(sections[section], 'type')
        if (now !== next) push({ kind: 'orientation', value: next ? 'landscape' : 'portrait' })
        else if (type !== 'continuous' && section < sections.length) push({ kind: 'pageBreak' })
      }
    }
    flushList(); flushCode()
    return result
  }

  align(properties: Element | undefined, dir: Direction): Align | undefined {
    const value = val(properties, 'jc')
    if (value === 'center') return 'center'
    if (value === 'both' || value === 'distribute') return 'justify'
    // In a right-to-left paragraph Word's "right"/"end" means the left edge.
    if (value === 'right' || value === 'end') return dir === 'rtl' ? 'left' : 'right'
    return undefined
  }

  table(table: Element): Block {
    const rows = [...this.children(table)].filter((node) => node.localName === 'tr' && !kid(kid(node, 'trPr'), 'del'))
    // A frame around monospaced lines is a code block.
    const only = rows.length === 1 ? [...this.children(rows[0])].filter((node) => node.localName === 'tc') : []
    if (only.length === 1 && find(only[0], 'rFonts').some((font) => MONO.test(attr(font, 'ascii') ?? ''))) {
      const code = this.blocks(only[0])
      if (code.length === 1 && code[0].kind === 'code') return code[0]
    }
    const properties = kid(table, 'tblPr'), look = kid(properties, 'tblLook')
    const layout = rows.map((row) => {
      const cells: { element: Element | null; at: number; span: number; merge?: string }[] = []
      const before = Number(val(kid(row, 'trPr'), 'gridBefore') ?? 0)
      let at = before
      if (before) cells.push({ element: null, at: 0, span: before })
      for (const element of [...this.children(row)].filter((node) => node.localName === 'tc')) {
        const cellProperties = kid(element, 'tcPr'), span = Math.max(1, Number(val(cellProperties, 'gridSpan') ?? 1)), merge = kid(cellProperties, 'vMerge')
        cells.push({ element, at, span, ...(merge ? { merge: attr(merge, 'val') ?? 'continue' } : {}) })
        at += span
      }
      return cells
    })
    const shadeOf = (element: Element) => { const fill = attr(kid(kid(element, 'tcPr'), 'shd'), 'fill')?.toUpperCase(); return fill && /^[0-9A-F]{6}$/.test(fill) && fill !== 'FFFFFF' ? fill : undefined }
    const isBold = (element: Element) => { const runs = find(element, 'r').filter((run) => find(run, 't').some((text) => text.textContent?.trim())); return runs.length > 0 && runs.every((run) => on(kid(run, 'rPr'), 'b')) }
    let headerRows = 0
    while (headerRows < rows.length && on(kid(rows[headerRows], 'trPr'), 'tblHeader')) headerRows++
    if (!headerRows && rows.length > 1) {
      const cells = layout[0].flatMap((cell) => cell.element ?? []), filled = cells.filter((cell) => find(cell, 't').length)
      const styled = (attr(look, 'firstRow') === '1' || (parseInt(attr(look, 'val') ?? '0', 16) & 0x20) > 0)
        && [...this.chain(val(properties, 'tblStyle'))].some((style) => kids(style.element, 'tblStylePr').some((part) => attr(part, 'type') === 'firstRow'))
      const second = layout[1].flatMap((cell) => cell.element ?? [])
      if (styled || (cells.length > 1 && cells.every(shadeOf) && !second.every(shadeOf)) || (filled.length > 1 && filled.every(isBold) && !second.every(isBold))) headerRows = 1
    }
    const output = layout.map((cells, rowIndex) => cells.flatMap((cell): Cell[] => {
      if (cell.merge === 'continue' && layout[rowIndex - 1]?.some((above) => above.at === cell.at && above.merge)) return []
      const span = cell.span > 1 ? { colspan: cell.span } : {}
      if (!cell.element) return [{ text: '', ...span }]
      let rowspan = 1
      if (cell.merge) while (layout[rowIndex + rowspan]?.some((below) => below.at === cell.at && below.merge === 'continue')) rowspan++
      const header = rowIndex < headerRows, shade = this.options.keepColors && !header ? shadeOf(cell.element) : undefined
      let content = this.blocks(cell.element, header, true)
      if (!shade) content = content.map(dropLightText)
      const aligned = content[0]?.kind === 'paragraph' && !header ? content[0].align : undefined
      if (content.every((block) => block.kind === 'paragraph' && (header || block.align === aligned))) for (const block of content) if (block.kind === 'paragraph') delete block.align
      const extra = { ...span, ...(rowspan > 1 ? { rowspan } : {}), ...(aligned && content.every((block) => block.kind === 'paragraph' && !block.align) ? { align: aligned } : {}), ...(shade ? { shade } : {}) }
      // Plain paragraphs share one text, separated by blank lines.
      if (content.length > 1 && content.every((block) => block.kind === 'paragraph' && !block.dir && !block.id && !block.align)) content = [{ kind: 'paragraph', text: content.map((block) => (block as { text: string }).text).join('\n\n') }]
      const only = content[0]
      return !content.length ? [{ text: '', ...extra }] : content.length === 1 && only.kind === 'paragraph' && !only.dir && !only.id ? [{ text: only.text, ...extra }] : [{ content, ...extra }]
    }))
    const grid = kids(kid(table, 'tblGrid'), 'gridCol').map((column) => Number(attr(column, 'w') ?? 0)), total = grid.reduce((sum, width) => sum + width, 0)
    const widths = grid.length > 1 && grid.every((width) => width > 0) ? grid.map((width) => Math.max(1, Math.round((width / total) * 100))) : undefined
    const style = this.styles.get(val(properties, 'tblStyle') ?? '')?.name
    return { kind: 'table', rows: output, headerRows, ...(widths ? { widths } : {}), ...(style && !/^(?:table grid|normal table|table normal)$/i.test(style) ? { style } : {}), ...(on(properties, 'bidiVisual') ? { dir: 'rtl' as const } : {}) }
  }
}

// White text without its dark cell would vanish on the page.
function dropLightText(block: Block): Block {
  if (block.kind !== 'paragraph' || !block.text.includes('<color=')) return block
  return { ...block, text: block.text.replace(/<color=([0-9A-F]{6})>(.*?)<\/color>/gs, (all, color: string, text: string) => (channels(color).every((channel) => channel > 0xe0) ? text : all)) }
}

export function buildLists(entries: { mark: ListMark; text: string }[]): Block[] {
  const blocks: Extract<Block, { kind: 'list' }>[] = []
  const base = Math.min(...entries.map((entry) => entry.mark.level))
  let path: { level: number; items: ListItem[]; type: ListType; next: number }[] = []
  for (const { mark, text } of entries) {
    const level = mark.level - base
    while (path.length > 1 && path[path.length - 1].level > level) path.pop()
    let top = path[path.length - 1]
    const root = path.length === 1 && top.level >= level
    if (!top || (root && (top.type !== mark.type || (mark.type !== 'bullet' && mark.number !== top.next)))) {
      const block: Extract<Block, { kind: 'list' }> = { kind: 'list', type: mark.type, items: [], ...(mark.type !== 'bullet' && mark.number !== 1 ? { start: mark.number } : {}) }
      blocks.push(block)
      top = { level, items: block.items, type: mark.type, next: mark.number }
      path = [top]
    } else if (top.level < level) {
      const parent = top.items[top.items.length - 1]
      if (!parent.list) { parent.list = []; parent.type = mark.type; if (mark.type !== 'bullet' && mark.number !== 1) parent.start = mark.number }
      top = { level, items: parent.list, type: mark.type, next: mark.number }
      path.push(top)
    }
    top.items.push({ text })
    top.next = mark.number + 1
  }
  return blocks
}

const CORE: Record<string, string> = { subject: 'subject', creator: 'author', keywords: 'keywords', category: 'category', description: 'comments' }

export async function readWord(bytes: ArrayBuffer | Uint8Array, name: string, options: ReadOptions): Promise<ReadResult> {
  const { zip, main } = await openWord(bytes, name)
  const document = (await readPart(zip, main))!, body = find(document, 'body')[0]
  const reader = new WordReader(zip, main, await readRels(zip, main), options)
  await reader.load(body)
  const blocks = reader.blocks(body)
  while (blocks.length && (blocks[blocks.length - 1].kind === 'pageBreak' || blocks[blocks.length - 1].kind === 'orientation')) blocks.pop()

  // The document's usual body style says nothing about a single paragraph; the template brings its own.
  const styled = blocks.filter((block) => block.kind === 'paragraph'), uses = new Map<string, number>()
  for (const block of styled) if (block.style && !/^(?:title|subtitle|caption|toc|quote|intense)/i.test(block.style)) uses.set(block.style, (uses.get(block.style) ?? 0) + 1)
  const usual = [...uses].find(([, count]) => count > 2 && count > styled.length / 2)?.[0]
  if (usual) for (const block of styled) if (block.style === usual) delete block.style

  // Everything before the first heading is the cover / document-control part.
  const first = blocks.findIndex((block) => block.kind === 'heading')
  const frontMatter = first > 0 ? blocks.slice(0, first) : [], content = first > 0 ? blocks.slice(first) : blocks
  while (frontMatter.length && frontMatter[frontMatter.length - 1].kind === 'pageBreak') frontMatter.pop()
  const orientation = [...frontMatter].reverse().find((block) => block.kind === 'orientation')
  if (orientation?.kind === 'orientation') {
    while (frontMatter[frontMatter.length - 1]?.kind === 'orientation') frontMatter.pop()
    if (orientation.value === 'landscape') content.unshift({ ...orientation })
  }

  // The cover of our own layout is drawn again on the way back; only its values are kept.
  const facts = new Map(frontMatter.flatMap((block) => (block.kind === 'table' && block.rows.every((row) => row.length === 2) ? block.rows.map((row) => [plainText(row[0].text ?? '').toLowerCase(), plainText(row[1].text ?? '')] as const) : [])))
  const own = facts.has('classification'), coverText = frontMatter.filter((block) => block.kind === 'paragraph').map((block) => ({ text: plainText((block as { text: string }).text), title: (block as { style?: string }).style?.toLowerCase() === 'title' }))

  const packageRels = [...(await readRels(zip, '')).values()]
  const core = await readPart(zip, packageRels.find((rel) => rel.type === 'core-properties')?.target)
  const custom = await readPart(zip, packageRels.find((rel) => rel.type === 'custom-properties')?.target)
  const fields: Record<string, string> = {}
  for (const element of core ? kids(core.documentElement) : []) if (CORE[element.localName] && element.textContent?.trim()) fields[CORE[element.localName]] = element.textContent.trim()
  for (const element of custom ? kids(custom.documentElement) : []) {
    const key = element.getAttribute('name') ?? '', value = element.textContent?.trim()
    if (key && value && !/^(?:MSIP_|_|ClassificationContentMarking|Order$|ContentTypeId|MediaService|TaxKeyword|xd_)/i.test(key)) fields[key] = value
  }
  const titleBlock = blocks.find((block) => block.kind === 'paragraph' && block.style?.toLowerCase() === 'title')
  if (own) {
    const at = coverText.findIndex((entry) => entry.title)
    // What follows the cover, such as a revision table, belongs to the document; the contents list is made anew.
    const end = frontMatter.findIndex((block) => block.kind === 'table' && block.rows.some((row) => /^classification$/i.test(plainText(row[0].text ?? ''))))
    const kept = frontMatter.slice(end + 1).filter((block) => block.kind !== 'toc' && block.kind !== 'pageBreak' && !(block.kind === 'paragraph' && /^toc heading$/i.test(block.style ?? '')))
    frontMatter.splice(0, frontMatter.length, ...kept)
    for (const [name, value] of [['Version', facts.get('document version')], ['classification', facts.get('classification')], ['coverLabel', coverText[at - 1]?.text], ['coverText', at < 0 ? undefined : coverText[at + 1]?.text]]) if (name && value) fields[name] = value
  }
  const title = (titleBlock?.kind === 'paragraph' ? plainText(titleBlock.text).replace(/\s+/g, ' ').trim() : '')
    || (core ? kids(core.documentElement, 'title')[0]?.textContent?.trim() : '') || name.replace(/\.[^.]+$/, '')

  const relTypes = [...reader.rels.values()].map((rel) => rel.type)
  const comments = relTypes.includes('comments') ? await reader.part('comments') : undefined
  if (comments && kids(comments.documentElement).length) reader.note('Comments were left out.')
  if (relTypes.includes('header') || relTypes.includes('footer')) reader.note('Headers and footers were left out: the Word layout has its own.')
  const notices = [...reader.notices].map(([message, count]) => (count > 1 && /^(?:A|An) /.test(message) ? `${message} (${count} times)` : message))
  return { document: { title, fields, frontMatter, content, images: reader.images }, notices }
}
