// The team's fixed Word layout: cover, header, footer and styles. Written here in code, so the reference document
// (and the names, labels and tenant IDs in it) is not part of the app.
import JSZip from 'jszip'
import type { Cover } from './model'
import { escapeXml, PACKAGE_RELS, R, W } from './xml'

export const SYSTEM = 'UFS', CLASSIFICATION = 'Ejada Internal Use Only'
export interface CoverData extends Cover { title: string; version: string; classification: string; contents: boolean }

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const NAVY = '1C4B85', TEAL = '0F88A1', GREY = '6B7280'
const fonts = (name: string) => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}" w:eastAsia="${name}" w:cs="${name}"/>`
const look = (size: number, color = '', bold = false, font = 'Aptos') => `<w:rPr>${fonts(font)}${bold ? '<w:b/><w:bCs/>' : ''}${color ? `<w:color w:val="${color}"/>` : ''}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`
const run = (text: string, format: string) => `<w:r>${format}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`
const field = (code: string, format = '', shown = '1') => `<w:r>${format}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${format}<w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r>${format}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${format}<w:t>${shown}</w:t></w:r><w:r>${format}<w:fldChar w:fldCharType="end"/></w:r>`

const paragraphStyle = (id: string, name: string, paragraph: string, format = '', next = 'Normal') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="${next}"/><w:qFormat/><w:pPr>${paragraph}</w:pPr>${format}</w:style>`
const heading = (level: number, size: number, before: number, after: number) => paragraphStyle(`Heading${level}`, `heading ${level}`, `<w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="${after}"/><w:outlineLvl w:val="${level - 1}"/>`, look(size, NAVY, false, 'Aptos Display'))
const toc = (level: number) => paragraphStyle(`TOC${level}`, `toc ${level}`, `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs><w:spacing w:after="60"/><w:ind w:left="${(level - 1) * 240}"/>`)
const side = (name: string) => `<w:${name} w:val="single" w:sz="4" w:space="0" w:color="BFC5CC"/>`

const STYLES = `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>${fonts('Aptos')}<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
${heading(1, 36, 360, 160)}${heading(2, 32, 160, 80)}${heading(3, 28, 160, 80)}${heading(4, 24, 120, 60)}${heading(5, 22, 120, 60)}${heading(6, 22, 120, 60)}
${paragraphStyle('Title', 'Title', '<w:spacing w:after="80" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>', look(68, NAVY, true, 'Aptos Display').replace('<w:sz ', '<w:spacing w:val="-10"/><w:sz '))}
${paragraphStyle('Subtitle', 'Subtitle', '<w:spacing w:after="160"/>', look(24, '404040'))}
${paragraphStyle('TOCHeading', 'TOC Heading', '<w:keepNext/><w:spacing w:before="360" w:after="160"/>', look(36, NAVY, false, 'Aptos Display'))}
${[1, 2, 3].map(toc).join('')}
${paragraphStyle('Caption', 'caption', '<w:spacing w:after="200"/>', `<w:rPr><w:i/><w:iCs/><w:color w:val="${GREY}"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>`)}
${paragraphStyle('ListParagraph', 'List Paragraph', '<w:ind w:left="720"/><w:contextualSpacing/>', '', 'ListParagraph')}
${['Header', 'Footer'].map((name) => paragraphStyle(name, name.toLowerCase(), '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', '', name)).join('')}
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="${NAVY}"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="table" w:customStyle="1" w:styleId="ReportTable"><w:name w:val="Report Table"/><w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:jc w:val="center"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(side).join('')}</w:tblBorders><w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:bCs/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${TEAL}"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="band2Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="EDEDED"/></w:tcPr></w:tblStylePr></w:style>
</w:styles>`

function cover(data: CoverData) {
  const none = (name: string) => `<w:${name} w:val="nil"/>`
  const cell = (width: number, content: string) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:tcBorders>${none('top')}${none('left')}<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D9DEE5"/>${none('right')}</w:tcBorders><w:tcMar><w:top w:w="70" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="70" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${content}</w:p></w:tc>`
  const rows = [['Document version', data.version], ...data.rows, ['Classification', data.classification]].filter(([, value]) => value)
  return `${'<w:p><w:pPr><w:spacing w:before="0" w:after="240"/></w:pPr></w:p>'.repeat(6)}
<w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr>${run(data.label ?? [SYSTEM, data.module && `${data.module} module`.toUpperCase()].filter(Boolean).join('  |  '), look(22, TEAL, true))}</w:p>
<w:p><w:pPr><w:pStyle w:val="Title"/><w:pBdr><w:bottom w:val="single" w:sz="18" w:space="8" w:color="${TEAL}"/></w:pBdr><w:spacing w:before="0" w:after="120"/></w:pPr>${run(data.title, look(68, NAVY, true, 'Aptos Display'))}</w:p>
<w:p><w:pPr><w:spacing w:before="120" w:after="600"/></w:pPr>${data.text ? run(data.text, look(24, '404040')) : ''}</w:p>
<w:tbl><w:tblPr><w:tblW w:w="7000" w:type="dxa"/><w:jc w:val="left"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="4400"/></w:tblGrid>${rows.map(([name, value]) => `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(2600, run(name, look(20, GREY, true)))}${cell(4400, run(value, look(20, '1F2937')))}</w:tr>`).join('')}</w:tbl>
<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`
}

// The yellow classification marking, centred at the bottom edge of the page.
const marking = (text: string, id: number) => `<w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>${text ? `<w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251658240 + id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV><wp:extent cx="1204595" cy="357505"/><wp:effectExtent l="0" t="0" r="14605" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Classification ${id}" descr="${escapeXml(text)}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1204595" cy="357505"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:spacing w:after="0"/></w:pPr>${run(text, look(20, 'FFFF00', false, 'Calibri'))}</w:p></w:txbxContent></wps:txbx><wps:bodyPr rot="0" vertOverflow="overflow" horzOverflow="overflow" vert="horz" wrap="none" lIns="0" tIns="0" rIns="0" bIns="190500" anchor="b" anchorCtr="0"><a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>` : ''}</w:p>`
const FOOTER_NS = `xmlns:w="${W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"`

export async function builtinTemplate(data: CoverData): Promise<Uint8Array> {
  const zip = new JSZip(), office = 'application/vnd.openxmlformats-officedocument.wordprocessingml', small = look(16, GREY), tabs = '<w:r><w:tab/><w:tab/></w:r>'
  const parts: [string, string, string, string][] = [
    ['styles', 'styles', 'styles', STYLES],
    ['settings', 'settings', 'settings', `<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:updateFields w:val="true"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`],
    ['header1', 'header', 'header', `<w:hdr xmlns:w="${W}"><w:p><w:pPr><w:pStyle w:val="Header"/><w:spacing w:after="80"/></w:pPr></w:p><w:p><w:pPr><w:pStyle w:val="Header"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="${TEAL}"/></w:pBdr><w:spacing w:before="0" w:after="0"/></w:pPr>${run(data.title, look(16, NAVY, true))}${data.version ? tabs + run(`Version ${data.version}`, small) : ''}</w:p></w:hdr>`],
    ['footer1', 'footer', 'footer', `<w:ftr ${FOOTER_NS}>${marking(data.classification, 1)}<w:p><w:pPr><w:pStyle w:val="Footer"/><w:spacing w:before="40" w:after="0"/></w:pPr>${run([data.title, data.version && `v${data.version}`].filter(Boolean).join('  |  '), small)}${tabs}${run('Page ', small)}${field('PAGE', small)}${run(' of ', small)}${field('NUMPAGES', small)}</w:p></w:ftr>`],
    ['footer2', 'footer', 'footer', `<w:ftr ${FOOTER_NS}>${marking(data.classification, 2)}</w:ftr>`],
  ]
  zip.file('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${office}.document.main+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${parts.map(([name, , type]) => `<Override PartName="/word/${name}.xml" ContentType="${office}.${type}+xml"/>`).join('')}</Types>`)
  zip.file('_rels/.rels', `${HEAD}<Relationships xmlns="${PACKAGE_RELS}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`)
  zip.file('docProps/core.xml', `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title></dc:title></cp:coreProperties>`)
  zip.file('word/_rels/document.xml.rels', `${HEAD}<Relationships xmlns="${PACKAGE_RELS}">${parts.map(([name, type], index) => `<Relationship Id="rId${index + 1}" Type="${R}/${type}" Target="${name}.xml"/>`).join('')}</Relationships>`)
  for (const [name, , , xml] of parts) zip.file(`word/${name}.xml`, HEAD + xml)
  const contents = data.contents ? `<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr><w:r><w:t>Contents</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${field('TOC \\o "1-3" \\h \\z \\u')}</w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p>` : ''
  zip.file('word/document.xml', `${HEAD}<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${cover(data)}${contents}<w:p><w:r><w:t>{{content}}</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:footerReference w:type="first" r:id="rId5"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/><w:titlePg/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>`)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
