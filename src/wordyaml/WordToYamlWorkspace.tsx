import { useMemo, useRef, useState } from 'react'
import { ArrowDownToLine, ArrowRight, Check, CircleAlert, Code2, FileInput, Info, LoaderCircle } from 'lucide-react'
import { download, errorText, fileStem } from '../shared/files'
import { stem, zipBundle, type YamlBundle } from './bundle'
import { eachBlock, writeYaml } from './model'
import { readWord, type ReadResult } from './read'
import { hasCards } from '../openapi/cards'
import { cardsToOpenApi } from '../openapi/openapi'
import { DOCX_LIMIT } from './xml'
import './wordyaml.css'

export default function WordToYamlWorkspace({ onEdit }: { onEdit: (bundle: YamlBundle) => void }) {
  const [source, setSource] = useState<{ name: string; bytes: ArrayBuffer } | null>(null)
  const [result, setResult] = useState<ReadResult | null>(null)
  const [name, setName] = useState('')
  const [keepColors, setKeepColors] = useState(true)
  const [embed, setEmbed] = useState(false)
  const [layout, setLayout] = useState(false)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [notice, setNotice] = useState('')
  const input = useRef<HTMLInputElement>(null)
  const request = useRef(0)

  const api = useMemo(() => (result && hasCards(result.document) ? cardsToOpenApi(result.document) : null), [result])
  const openApi = api !== null && !layout
  const yaml = useMemo(() => (!result ? '' : openApi ? api.yaml : writeYaml(result.document, embed)), [result, api, openApi, embed])
  const counts = useMemo(() => {
    const blocks = result ? [...eachBlock([...result.document.frontMatter, ...result.document.content])] : []
    const count = (kind: string) => blocks.filter((block) => block.kind === kind).length
    return `${count('heading')} headings / ${count('table')} tables / ${count('image')} pictures`
  }, [result])
  const images = result?.document.images ?? new Map<string, Uint8Array>()
  const asZip = !openApi && images.size > 0 && !embed, filename = fileStem(name || 'document')

  async function convert(file: { name: string; bytes: ArrayBuffer }, colors: boolean) {
    const id = ++request.current
    setBusy(true); setError(''); setNotice('')
    try {
      const next = await readWord(file.bytes, file.name, { keepColors: colors })
      if (id !== request.current) return
      setResult(next); setNotice('YAML ready')
    } catch (failure) { if (id === request.current) { setResult(null); setError(errorText(failure)) } } finally { if (id === request.current) setBusy(false) }
  }
  async function open(file: File | undefined) {
    if (!file) return
    setError(''); setNotice('')
    try {
      if (/\.doc$/i.test(file.name)) throw new Error('This is an old .doc file. In Word, use Save As → Word Document (.docx), then try again.')
      if (!/\.(?:docx|docm|dotx|dotm)$/i.test(file.name)) throw new Error('Choose a Word document (.docx).')
      if (file.size > DOCX_LIMIT) throw new Error('The Word file exceeds the 50 MB limit.')
      const next = { name: file.name, bytes: await file.arrayBuffer() }
      setSource(next); setName(stem(file.name))
      await convert(next, keepColors)
    } catch (failure) { setResult(null); setSource(null); setError(errorText(failure)) }
  }
  async function save() {
    try {
      if (asZip) download(await zipBundle(yaml, images, filename), `${filename}.zip`, 'application/zip')
      else download(yaml, `${filename}.yaml`, 'application/yaml;charset=utf-8')
      setNotice(asZip ? 'ZIP downloaded: the YAML and its pictures' : 'YAML downloaded')
    } catch (failure) { setError(errorText(failure)) }
  }

  return (
    <main className="workspace" aria-label="Word to YAML workspace">
      <section className="document-toolbar wy-toolbar" aria-label="Word to YAML actions">
        <div className="document-name">
          <label htmlFor="wy-name">File name</label>
          <div className="filename-field"><input id="wy-name" value={name} maxLength={120} disabled={!result} autoComplete="off" spellCheck={false} placeholder="Open a Word document first"
            onChange={(event) => setName(event.target.value)} /><span>{asZip ? '.zip' : '.yaml'}</span></div>
        </div>
        <div className="export-actions wy-actions">
          <button type="button" className="button secondary" disabled={busy} onClick={() => input.current?.click()}>
            {busy ? <LoaderCircle className="spin" size={16} aria-hidden="true" /> : <FileInput size={16} aria-hidden="true" />}Open Word document
          </button>
          <button type="button" className="button secondary" disabled={!result || busy} onClick={() => void save()}><ArrowDownToLine size={16} aria-hidden="true" />{asZip ? 'Download ZIP' : 'Download YAML'}</button>
          <button type="button" className="button primary" disabled={!result || busy} onClick={() => result && onEdit({ yaml: openApi ? yaml : writeYaml(result.document), images: openApi ? new Map() : images, name: name || 'document' })}><ArrowRight size={16} aria-hidden="true" />Edit and convert</button>
        </div>
        <input ref={input} className="visually-hidden" type="file" accept=".docx,.docm,.dotx,.dotm" tabIndex={-1} aria-label="Word document file"
          onChange={(event) => { const file = event.target.files?.[0]; event.target.value = ''; void open(file) }} />
      </section>
      <div className="wy-options" role="group" aria-label="Conversion options">
        {api && <label>Format <select value={layout ? 'document' : 'openapi'} onChange={(event) => setLayout(event.target.value === 'document')}>
          <option value="openapi">OpenAPI 3 (Swagger)</option><option value="document">Document text and tables</option></select></label>}
        {!openApi && <>
        <label><input type="checkbox" checked={keepColors} disabled={busy} onChange={(event) => { setKeepColors(event.target.checked); if (source) void convert(source, event.target.checked) }} />Keep text colours and cell shading</label>
        <label><input type="checkbox" checked={embed} onChange={(event) => setEmbed(event.target.checked)} />Put pictures inside the YAML (one large file instead of a ZIP)</label>
        </>}
      </div>
      <div className={`status-area wy-status ${error ? 'has-error' : ''}`}>
        <div className="status-line" role="status" aria-live="polite">
          {busy ? <LoaderCircle size={14} className="spin" aria-hidden="true" /> : error ? <CircleAlert size={14} aria-hidden="true" /> : result ? <Check size={14} aria-hidden="true" /> : <span className="status-dot" />}
          <span>{busy ? 'Reading the Word document' : error ? 'Action required' : notice || (result ? 'YAML ready' : 'Open a Word document (.docx) to start')}</span>
        </div>
        {error && <p className="error-message" role="alert">{error}</p>}
      </div>
      {result && <Notices title="Check after converting" notices={[...(openApi ? api.notices : []), ...result.notices]} />}
      <section className="wy-editor" aria-label="YAML result">
        <div className="pane-toolbar"><h2><Code2 size={16} aria-hidden="true" />YAML</h2></div>
        <textarea className="source-editor" aria-label="Converted YAML" readOnly value={yaml} wrap="off" spellCheck={false} placeholder="The YAML appears here." />
        <div className="editor-footer"><span>{!result ? '-' : openApi ? `OpenAPI 3.0 / ${api.count} APIs` : counts}</span><span>{yaml.length.toLocaleString()} characters</span></div>
      </section>
    </main>
  )
}

export function Notices({ title, notices }: { title: string; notices: string[] }) {
  if (!notices.length) return null
  return <section className="wy-notices" aria-label={title}><h2><Info size={15} aria-hidden="true" />{title}</h2><ul>{notices.map((notice) => <li key={notice}>{notice}</li>)}</ul></section>
}
