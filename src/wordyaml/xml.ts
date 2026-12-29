import JSZip from 'jszip'

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const PACKAGE_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
export const DOCX_LIMIT = 50 * 1024 * 1024
export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

export const kids = (element: Element | undefined, name?: string) => (element ? Array.from(element.children).filter((child) => !name || child.localName === name) : [])
export const kid = (element: Element | undefined, name: string) => kids(element, name)[0] as Element | undefined
export const find = (element: Element | Document, name: string) => Array.from(element.getElementsByTagNameNS('*', name))
export const attr = (element: Element | undefined, name: string) => element?.getAttribute(`w:${name}`) ?? undefined
export const val = (element: Element | undefined, name: string) => attr(kid(element, name), 'val')
export const on = (element: Element | undefined, name: string) => {
  const property = kid(element, name)
  return property ? !['0', 'false', 'off', 'none'].includes(attr(property, 'val') ?? '1') : undefined
}
export const escapeXml = (value: string) => Array.from(value)
  .filter((character) => { const code = character.codePointAt(0)!; return code >= 32 || code === 9 || code === 10 }).join('')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

export function parseXml(source: string, name: string): Document {
  const document = new DOMParser().parseFromString(source.replace(/^\uFEFF/, ''), 'application/xml')
  if (document.getElementsByTagName('parsererror').length) throw new Error(`The Word file is damaged: ${name} cannot be read.`)
  return document
}
const serialize = (node: Node) => new XMLSerializer().serializeToString(node)
// Copies template properties into generated XML. XML engines disagree on how to declare prefixes of a detached node,
// so only the prefixes the generated content declares (w, r, xml) are written; vendor extensions are dropped.
export function copyXml(element: Element): string {
  if (!/^w:/.test(element.nodeName)) return ''
  const attributes = Array.from(element.attributes).filter((attribute) => /^(?:w|r|xml):/.test(attribute.name)).map((attribute) => ` ${attribute.name}="${escapeXml(attribute.value)}"`).join('')
  return `<${element.nodeName}${attributes}>${element.children.length ? Array.from(element.children).map(copyXml).join('') : escapeXml(element.textContent ?? '')}</${element.nodeName}>`
}
export const serializePart = (document: Document) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialize(document.documentElement)}`

export const relsPath = (part: string) => part.replace(/([^/]*)$/, '_rels/$1.rels')
export function resolvePath(part: string, target: string) {
  if (target.startsWith('/')) return target.slice(1)
  const path = part.split('/').slice(0, -1)
  for (const step of target.split('/')) {
    if (step === '..') path.pop()
    else if (step !== '.') path.push(step)
  }
  return path.join('/')
}

export interface Rel { id: string; type: string; target: string; external: boolean }
export async function readRels(zip: JSZip, part: string): Promise<Map<string, Rel>> {
  const file = zip.file(relsPath(part))
  if (!file) return new Map()
  const document = parseXml(await file.async('string'), relsPath(part))
  return new Map(kids(document.documentElement, 'Relationship').map((element) => {
    const external = element.getAttribute('TargetMode') === 'External', target = element.getAttribute('Target') ?? ''
    const id = element.getAttribute('Id') ?? ''
    return [id, { id, external, type: (element.getAttribute('Type') ?? '').split('/').pop() ?? '', target: external ? target : resolvePath(part, target) }]
  }))
}

export async function openWord(bytes: ArrayBuffer | Uint8Array, name: string): Promise<{ zip: JSZip; main: string }> {
  const head = new Uint8Array(bytes instanceof Uint8Array ? bytes.slice(0, 4) : bytes.slice(0, 4))
  if (head[0] === 0xd0 && head[1] === 0xcf) throw new Error(`${name} is an old .doc file or is password-protected. In Word, remove the password or use Save As → Word Document (.docx), then try again.`)
  let zip: JSZip
  try { zip = await JSZip.loadAsync(bytes) } catch { throw new Error(`${name} is not a valid Word document.`) }
  const main = [...(await readRels(zip, '')).values()].find((rel) => rel.type === 'officeDocument')?.target
  if (!main || !zip.file(main) || !/<(?:\w+:)?document[\s>]/.test((await zip.file(main)!.async('string')).slice(0, 5000))) throw new Error(`${name} is not a Word document.`)
  return { zip, main }
}
export async function readPart(zip: JSZip, path: string | undefined): Promise<Document | undefined> {
  const file = path ? zip.file(path) : null
  return file ? parseXml(await file.async('string'), path!) : undefined
}
