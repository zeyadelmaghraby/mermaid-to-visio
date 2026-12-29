// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { formatInline, parseInline, type Run } from './inline'
import { readYaml, writeYaml, type Block, type WordDocument } from './model'
import { readWord } from './read'
import { inspectTemplate, renderWord } from './write'
import { PIXEL, SAMPLE_YAML, sampleTemplate } from './fixture'
import { builtinTemplate } from './builtin'
import { parseXml, W } from './xml'

const sample = (): WordDocument => ({ ...readYaml(SAMPLE_YAML), images: new Map([['media/image1.png', PIXEL]]) })
const render = (word: WordDocument, template: Uint8Array | null = null, options = {}) => renderWord(word, template, 'template.docx', { placement: 'auto', tableLook: 'auto', ...options })
const part = async (bytes: Uint8Array, name = 'word/document.xml') => (await JSZip.loadAsync(bytes)).file(name)!.async('string')
const text = (xml: string) => Array.from(parseXml(xml, 'test').getElementsByTagNameNS(W, 'p')).map((paragraph) => Array.from(paragraph.getElementsByTagNameNS(W, 't')).map((node) => node.textContent).join(''))
// Replaces the body of the plain layout, to test reading hand-written Word XML.
const wordWith = async (body: string, parts: Record<string, string> = {}) => {
  const zip = await JSZip.loadAsync(await builtinTemplate())
  zip.file('word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>${body}</w:body></w:document>`)
  for (const [name, content] of Object.entries(parts)) zip.file(name, content)
  return zip.generateAsync({ type: 'uint8array' })
}
const read = async (body: string, keepColors = true) => { const result = await readWord(await wordWith(body), 'test.docx', { keepColors }); return { ...result, blocks: [...result.document.frontMatter, ...result.document.content] } }
const run = (value: string, properties = '') => `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${value}</w:t></w:r>`

describe('inline markup', () => {
  it('round-trips any mix of styles and special characters', () => {
    const words = ['a', ' ', 'b c', '*', '\\', '**', '<u>', '[x]', '(y)', '](', ' lead', 'trail ', '<', 'C:\\dir\\', '\n', '</color>', 'نص', '_', '[', '***']
    let seed = 7
    const random = (limit: number) => { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor((seed / 2147483648) * limit) }
    for (let round = 0; round < 4000; round++) {
      const runs: Run[] = Array.from({ length: 1 + random(5) }, () => {
        const entry: Run = { text: words[random(words.length)] + words[random(words.length)] }
        if (!random(3)) entry.b = true
        if (!random(3)) entry.i = true
        if (!random(5)) entry.u = true
        if (!random(6)) entry.color = ['FF0000', '00AA00'][random(2)]
        if (!random(6)) entry.link = 'https://example.com/a_(b)?q=%2F'
        return entry
      })
      const written = formatInline(runs), parsed = parseInline(written)
      expect(parsed.map((entry) => entry.text).join(''), written).toBe(runs.map((entry) => entry.text).join(''))
      expect(formatInline(parsed), written).toBe(written)
      const flat = (list: Run[]) => list.flatMap((entry) => Array.from(entry.text).filter((character) => character.trim()).map((character) => [character, entry.b, entry.i, entry.u, entry.color, entry.link]))
      expect(flat(parsed), written).toEqual(flat(runs))
    }
  })
  it('leaves ordinary asterisks and brackets alone', () => {
    for (const value of ['2 * 3 * 4', 'Name *', '* note', 'a ** b', '[TBD]', 'x < y', 'C:\\temp']) expect(parseInline(value)).toEqual([{ text: value }])
  })
})

describe('YAML', () => {
  it('writes what it reads', () => {
    const word = readYaml(SAMPLE_YAML)
    expect(readYaml(writeYaml(word))).toEqual(word)
    expect(word.fields.Version).toBe('1.10')
  })
  it('embeds pictures on request', () => {
    expect(readYaml(writeYaml(sample(), true)).images.get('media/image1.png')).toEqual(PIXEL)
    expect(readYaml(writeYaml(sample())).images.size).toBe(0)
  })
  it.each([
    ['title: x\ncontent:\n  - headin: A', /Line 3: This block starts with "headin"/],
    ['content:\n  - heading: A\n    level: ten', /Line 3: level must be a whole number from 1 to 9/],
    ['content:\n  - paragraph: Note: this', /Line 2/],
    ['title: x', /needs a "content:" list/],
    ['', /empty/],
    ['content:\n  - table: []', /no rows/],
    ['contents: []', /"contents" is not a known key/],
  ])('explains the mistake in %j', (source, message) => { expect(() => readYaml(source)).toThrow(message) })
})

describe('Word → YAML', () => {
  it('returns the same document after YAML → Word → YAML', async () => {
    const word = sample()
    const { bytes } = await render(word, null, { placement: 'replace' })
    const result = await readWord(bytes, 'out.docx', { keepColors: true })
    // Only names that belong to the template or the package differ: table style, caption style and picture file.
    const neutral = (blocks: Block[]) => blocks.map((block) => (block.kind === 'table' ? { ...block, style: undefined } : block.kind === 'image' ? { ...block, src: '' } : block.kind === 'paragraph' ? { ...block, style: block.style?.toLowerCase() } : block))
    expect(neutral(result.document.content)).toEqual(neutral(word.content))
    expect(result.document.title, 'the title shown on the cover wins').toBe('Billing Service')
    expect([...result.document.images.values()]).toEqual([PIXEL])
    // The cover table picks up measured widths; its text is unchanged.
    expect(result.document.frontMatter[0]).toEqual(word.frontMatter[0])
    expect(result.document.frontMatter[1]).toMatchObject({ rows: (word.frontMatter[1] as Extract<Block, { kind: 'table' }>).rows })
  })
  it('accepts tracked insertions, drops deletions and says so', async () => {
    const { blocks, notices } = await read(`<w:p>${run('keep ')}<w:ins>${run('new')}</w:ins><w:del><w:r><w:delText>old</w:delText></w:r></w:del></w:p>`)
    expect(blocks).toEqual([{ kind: 'paragraph', text: 'keep new' }])
    expect(notices).toContain('Tracked changes were accepted.')
  })
  it('replaces a generated contents list with one toc line', async () => {
    const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
    const { blocks } = await read(`<w:p>${field('begin')}<w:r><w:instrText> TOC \\o "1-2" \\h </w:instrText></w:r>${field('separate')}${run('Intro')}${field('begin')}<w:r><w:instrText> PAGEREF _Toc1 </w:instrText></w:r>${field('separate')}${run('3')}${field('end')}</w:p><w:p>${run('Scope')}</w:p><w:p>${field('end')}</w:p><w:p>${run('After')}</w:p>`)
    expect(blocks).toEqual([{ kind: 'toc', value: '1-2' }, { kind: 'paragraph', text: 'After' }])
  })
  it('finds header rows and never leaves white text on a white page', async () => {
    const cell = (value: string, fill = '', color = '') => `<w:tc><w:tcPr>${fill && `<w:shd w:fill="${fill}"/>`}</w:tcPr><w:p>${run(value, color && `<w:b/><w:color w:val="${color}"/>`)}</w:p></w:tc>`
    const table = `<w:tbl><w:tr>${cell('Name', '002060', 'FFFFFF')}${cell('Type', '002060', 'FFFFFF')}</w:tr><w:tr>${cell('Id')}${cell('late', 'FFC7CE', '9C0006')}</w:tr></w:tbl>`
    expect((await read(table)).blocks).toEqual([{ kind: 'table', headerRows: 1, rows: [[{ text: 'Name' }, { text: 'Type' }], [{ text: 'Id' }, { text: '**<color=9C0006>late**</color>', shade: 'FFC7CE' }]] }])
    expect((await read(table, false)).blocks[0]).toMatchObject({ rows: [[{ text: 'Name' }, { text: 'Type' }], [{ text: 'Id' }, { text: '**late**' }]] })
  })
  it('moves text boxes into the flow and reports what is left out', async () => {
    const { blocks, notices } = await read(`<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><w:txbxContent><w:p>${run('In a box')}</w:p></w:txbxContent></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r></w:p>`)
    expect(blocks).toEqual([{ kind: 'paragraph', text: 'In a box' }])
    expect(notices.join()).toMatch(/text box/)
  })
  it('leaves out the usual body style but keeps special ones', async () => {
    const word = readYaml(`title: T\ncontent:\n  - heading: H\n${'  - paragraph: x\n'.repeat(4)}  - paragraph: Note\n    style: Caption`)
    const { document } = await readWord((await render(word, await sampleTemplate())).bytes, 'x.docx', { keepColors: true })
    expect(document.content.map((block) => ('style' in block ? block.style : undefined))).toEqual([undefined, undefined, undefined, undefined, undefined, 'caption'])
  })
  it('explains old .doc files and files that are not Word', async () => {
    await expect(readWord(Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0]), 'old.doc', { keepColors: true })).rejects.toThrow(/old \.doc file or is password-protected/)
    await expect(readWord(new TextEncoder().encode('hello'), 'x.docx', { keepColors: true })).rejects.toThrow(/not a valid Word document/)
  })
})

describe('YAML → Word with a template', () => {
  it('keeps the cover, fills split placeholders and replaces the sample text', async () => {
    const { bytes, notices } = await render(sample(), await sampleTemplate()), lines = text(await part(bytes))
    expect(lines[0]).toBe('Billing Service – Low Level Design v1.10')
    expect(lines[1]).toBe('Owner: {{owner}}')
    expect(notices.join()).toMatch(/asks for \{\{owner\}\}/)
    expect(lines.join('\n')).not.toMatch(/Sample|Stale|Annex/)
    expect(notices.join()).toMatch(/1? ?2 block\(s\) under front_matter were not added/)
    // Contents list shows the new headings (levels 1-2 of this template).
    expect(lines.slice(2, 5)).toEqual(['Introduction', 'Data', 'End'])
    expect(await part(bytes, 'word/settings.xml')).toMatch(/<w:updateFields w:val="true"\/><w:compat>/)
    expect(await part(bytes, 'word/header1.xml')).toContain('Billing Service – Low Level Design')
  })
  it('uses the template\'s body style, table look and page setup', async () => {
    const xml = await part((await render(sample(), await sampleTemplate())).bytes), document = parseXml(xml, 'test')
    expect(xml).toMatch(/<w:pStyle w:val="LLDBody"\/>/)
    expect(xml).toMatch(/w:fill="002060"/)
    const sections = Array.from(document.getElementsByTagNameNS(W, 'pgSz')).map((size) => [size.getAttribute('w:w'), size.getAttribute('w:orient')])
    // Portrait, the landscape part, portrait again; the template's own annex section is gone.
    expect(sections).toEqual([['11906', null], ['16838', 'landscape'], ['11906', null]])
  })
  it('writes at {{content}} and keeps what follows it', async () => {
    const template = await sampleTemplate((document) => document.replace('Sample heading', '{{content}}').replace('<w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">{{content}}', '</w:pPr><w:r><w:t xml:space="preserve">{{content}}'))
    const lines = text(await part((await render(sample(), template)).bytes))
    expect(lines.indexOf('Last line.')).toBeLessThan(lines.indexOf('Sample body one'))
    expect(lines).toContain('Annex')
    expect(lines.join()).not.toContain('{{content}}')
  })
  it('removes typed numbers when the template numbers headings, and leaves {{x}} in content alone', async () => {
    const word = readYaml('title: T\ncontent:\n  - heading: 1. Scope\n  - heading: 2. Goals\n  - paragraph: "Send {{title}} as is"')
    const { bytes, notices } = await render(word, await sampleTemplate()), lines = text(await part(bytes))
    expect(lines).toContain('Scope')
    expect(lines).toContain('Send {{title}} as is')
    expect(notices.join()).toMatch(/typed numbers were removed/)
    expect(text(await part((await render(word)).bytes))).toContain('1. Scope')
  })
  it('restarts numbering per list and reports missing pictures', async () => {
    const word = readYaml('title: T\ncontent:\n  - list: [a]\n    type: number\n  - paragraph: x\n  - list: [b]\n    type: number\n  - image: media/none.png')
    const { bytes, notices } = await render(word), ids = [...(await part(bytes)).matchAll(/<w:numId w:val="(\d+)"/g)].map((match) => match[1])
    expect(new Set(ids).size).toBe(2)
    expect(notices.join()).toMatch(/none\.png was not found/)
  })
  it('describes a template before it is used', async () => {
    const info = await inspectTemplate(await sampleTemplate(), 'template.docx')
    expect(info.placeholders).toEqual(['title', 'Version', 'owner'])
    expect(info.placement).toContain('Sample heading')
    expect(info.tableLooks.map((look) => look.label)).toEqual(['Like the template\'s table "Name Value"', 'Style: Report Table'])
    await expect(inspectTemplate(await sampleTemplate(), 'macro.dotm')).rejects.toThrow(/macros/)
  })
})
