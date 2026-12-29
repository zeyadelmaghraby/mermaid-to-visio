// A YAML file on its own, or a ZIP with document.yaml and its pictures under media/.
import JSZip from 'jszip'
import { DOCX_LIMIT } from './xml'

export interface YamlBundle { yaml: string; images: Map<string, Uint8Array>; name: string }
export const REPLACE_YAML = 'YAML → Word has edits that are not saved. Replace them with this document?'
const PICTURE = /\.(?:png|jpe?g|gif|bmp|tiff?|emf|wmf)$/i
export const stem = (name: string) => name.replace(/\.[^.]+$/, '')

export async function zipBundle(yaml: string, images: Map<string, Uint8Array>, name: string) {
  const zip = new JSZip()
  zip.file(`${name}.yaml`, yaml)
  for (const [path, bytes] of images) zip.file(path, bytes)
  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }) as Uint8Array<ArrayBuffer>
}

// Accepts any mix of one .yaml/.zip and picture files.
export async function openBundle(files: File[]): Promise<Omit<YamlBundle, 'yaml' | 'name'> & { yaml?: string; name?: string }> {
  const images = new Map<string, Uint8Array>()
  let yaml: string | undefined, name: string | undefined
  const text = (value: string, from: string) => {
    if (yaml !== undefined) throw new Error('Choose one YAML document at a time.')
    yaml = value; name = stem(from.split('/').pop()!)
  }
  for (const file of files) {
    if (file.size > DOCX_LIMIT) throw new Error(`${file.name} exceeds the 50 MB limit.`)
    if (/\.ya?ml$/i.test(file.name)) text(await file.text(), file.name)
    else if (PICTURE.test(file.name)) images.set(`media/${file.name}`, new Uint8Array(await file.arrayBuffer()))
    else if (/\.zip$/i.test(file.name)) {
      let zip: JSZip
      try { zip = await JSZip.loadAsync(await file.arrayBuffer()) } catch { throw new Error(`${file.name} is not a valid ZIP file.`) }
      const entries = Object.values(zip.files).filter((entry) => !entry.dir && !/(?:^|\/)(?:__MACOSX|\.)/.test(entry.name))
      const document = entries.filter((entry) => /\.ya?ml$/i.test(entry.name))
      if (document.length !== 1) throw new Error(`${file.name} must contain exactly one .yaml file; it has ${document.length}.`)
      text(await document[0].async('string'), document[0].name)
      const folder = document[0].name.replace(/[^/]*$/, '')
      for (const entry of entries) if (PICTURE.test(entry.name)) images.set(entry.name.startsWith(folder) ? entry.name.slice(folder.length) : entry.name, await entry.async('uint8array'))
    } else throw new Error('Choose a .yaml or .zip file, or picture files.')
  }
  return { yaml, name, images }
}
