// Synthetic documents for the tests: no customer text.
import JSZip from 'jszip'
import { builtinTemplate, type CoverData } from './builtin'
import { R, W } from './xml'

export const COVER: CoverData = { title: '{{title}}', version: '', classification: '', rows: [], contents: false }
export const PIXEL = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (character) => character.charCodeAt(0))

export const SAMPLE_YAML = `format: word-yaml/1
title: Billing Service – Low Level Design
fields:
  author: Design Team
  Version: "1.10"
front_matter:
  - paragraph: Billing Service
    style: Title
  - table:
      - [Version, Date, Change]
      - ["1.0", 1 May 2026, First issue]
    header_rows: 1
content:
  - heading: Introduction
    level: 1
    id: intro
  - paragraph: 'This is **bold**, *italic*, ***both***, <u>underlined</u>, H<sub>2</sub>O and a [link](https://example.com/a?b=1&c=2).'
  - paragraph: هذا نص عربي مع Billing API داخله.
  - paragraph: See the [introduction](#intro). Use 5 \\* 3 and C:\\temp.
    align: center
  - list:
      - First
      - text: Second
        list:
          - Nested **a**
          - Nested b
      - Third
    type: number
  - paragraph: Interruption
  - list:
      - Fourth
    type: number
    start: 4
  - list:
      - Bullet one
      - Bullet two
    type: bullet
  - heading: Data
    level: 2
  - table:
      - [Field, Type, Notes]
      - [Id, bigint, {text: Shared, rowspan: 2, shade: D9E2F3}]
      - [Name, nvarchar(20)]
      - [{text: Total, colspan: 2, align: right}, "007"]
    header_rows: 1
    widths: [30, 20, 50]
  - image: media/image1.png
    width: 4cm
    height: 4cm
    alt: A pixel
    align: center
  - paragraph: 'Figure 1: The pixel'
    style: Caption
  - orientation: landscape
  - heading: Wide part
    level: 3
  - code: |-
      {
        "a": 1
      }
  - orientation: portrait
  - heading: End
    level: 1
  - page_break: true
  - paragraph: Last line.
`

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const p = (text: string, properties = '') => `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`

// A company-style template: split {{title}}, numbered headings, a stale contents list, a sample table and a landscape annex.
export async function sampleTemplate(change: (document: string) => string = (document) => document): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await builtinTemplate(COVER))
  const cell = (text: string, fill: string, run = '') => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr>${run}</w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`
  const section = (wide: boolean) => `<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:pgSz w:w="${wide ? 16838 : 11906}" w:h="${wide ? 11906 : 16838}"${wide ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr>`
  zip.file('word/document.xml', change(`${HEAD}<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>
<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>{{ti</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>tle}} v{{Ver</w:t></w:r><w:r><w:t>sion}}</w:t></w:r></w:p>
${p('Owner: {{owner}}')}
<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Stale entry 1</w:t></w:r></w:p>
${p('Stale entry 2', '<w:pStyle w:val="TOC1"/>')}<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
${p('Sample heading', '<w:pStyle w:val="Heading1"/>')}
${p('Sample body one', '<w:pStyle w:val="LLDBody"/>')}${p('Sample body two', '<w:pStyle w:val="LLDBody"/>')}
<w:tbl><w:tblPr><w:tblStyle w:val="ReportTable"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>
<w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('Name', '002060', '<w:b/><w:color w:val="FFFFFF"/>')}${cell('Value', '002060', '<w:b/><w:color w:val="FFFFFF"/>')}</w:tr><w:tr>${cell('a', 'FFFFFF')}${cell('b', 'FFFFFF')}</w:tr></w:tbl>
<w:p><w:pPr>${section(false)}</w:pPr></w:p>
${p('Annex', '<w:pStyle w:val="Heading1"/>')}${section(true)}</w:body></w:document>`))
  const styles = await zip.file('word/styles.xml')!.async('string')
  zip.file('word/styles.xml', styles
    .replace('<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="360"', '<w:pPr><w:keepNext/><w:keepLines/><w:numPr><w:numId w:val="7"/></w:numPr><w:spacing w:before="360"')
    .replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="LLDBody"><w:name w:val="LLD Body"/><w:basedOn w:val="Normal"/></w:style></w:styles>'))
  zip.file('word/numbering.xml', `${HEAD}<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="3"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="3"/></w:num></w:numbering>`)
  zip.file('word/_rels/document.xml.rels', (await zip.file('word/_rels/document.xml.rels')!.async('string')).replace('</Relationships>', `<Relationship Id="rId9" Type="${R}/numbering" Target="numbering.xml"/></Relationships>`))
  zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace('</Types>', '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'))
  return zip.generateAsync({ type: 'uint8array' })
}
