import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState, type RefObject } from 'react'
import { ArrowDownToLine, Check, CircleAlert, Code2, FileInput, FileText, LoaderCircle, Trash2, Upload } from 'lucide-react'
import { download, errorText, fileStem } from '../shared/files'
import { openBundle, REPLACE_YAML, zipBundle, type YamlBundle } from './bundle'
import { eachBlock, readYaml } from './model'
import { isOpenApi, openApiToWord } from '../openapi/openapi'
import { YAML_SAMPLE } from './sample'
import { forgetTemplate, loadTemplate, saveTemplate, type SavedTemplate } from './store'
import { Notices } from './WordToYamlWorkspace'
import { inspectTemplate, renderWord, type Placement, type TemplateInfo } from './write'
import { DOCX_LIMIT, DOCX_MIME } from './xml'
import './wordyaml.css'

const START: YamlBundle = { yaml: YAML_SAMPLE, images: new Map(), name: 'Sample document' }

const readSource = (source: string) => (isOpenApi(source) ? openApiToWord(source) : { ...readYaml(source), apiCount: 0 })

export default function YamlToWordWorkspace({ incoming, unsaved }: { incoming: YamlBundle | null; unsaved: RefObject<boolean> }) {
  const [bundle, setBundle] = useState<YamlBundle>(incoming ?? START)
  const [taken, setTaken] = useState(incoming)
  const [template, setTemplate] = useState<SavedTemplate | null>(null)
  const [info, setInfo] = useState<TemplateInfo | null>(null)
  const [placement, setPlacement] = useState<Placement>('auto')
  const [tableLook, setTableLook] = useState('auto')
  const [front, setFront] = useState<boolean | null>(null)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [notice, setNotice] = useState('')
  const [notices, setNotices] = useState<string[]>([])
  const yamlInput = useRef<HTMLInputElement>(null), templateInput = useRef<HTMLInputElement>(null)
  const chosen = useRef(false)

  // A document handed over from Word → YAML replaces the text once.
  if (incoming !== taken) { setTaken(incoming); if (incoming) { setBundle(incoming); setNotices([]); setNotice(''); setError('') } }

  const describe = useCallback(async (next: SavedTemplate | null, place: Placement) => setInfo(await inspectTemplate(next?.bytes ?? null, next?.name ?? 'template.docx', place)), [])
  useEffect(() => {
    let active = true
    void (async () => {
      const saved = await loadTemplate()
      if (!active || chosen.current) return
      try { if (saved) { await describe(saved, 'auto'); if (active && !chosen.current) setTemplate(saved) } else await describe(null, 'auto') } catch { await describe(null, 'auto') }
    })()
    return () => { active = false }
  }, [describe])

  const yaml = useDeferredValue(bundle.yaml)
  const check = useMemo(() => { try { return { word: readSource(yaml), problem: '' } } catch (failure) { return { word: null, problem: errorText(failure) } } }, [yaml])
  const counts = useMemo(() => {
    const blocks = check.word ? [...eachBlock([...check.word.frontMatter, ...check.word.content])] : []
    const count = (kind: string) => blocks.filter((block) => block.kind === kind).length
    return `${count('heading')} headings / ${count('table')} tables / ${count('image')} pictures`
  }, [check])
  const missing = useMemo(() => {
    const names = new Set([...bundle.images.keys(), ...(check.word?.images.keys() ?? [])].map((name) => name.split('/').pop()))
    return check.word ? [...eachBlock([...check.word.frontMatter, ...check.word.content])].flatMap((block) => (block.kind === 'image' && !names.has(block.src.split(/[\\/]/).pop()) ? [block.src] : [])) : []
  }, [check, bundle.images])
  const problem = error || check.problem, hasFront = (check.word?.frontMatter.length ?? 0) > 0
  const includeFront = front ?? !(info?.hasCover ?? true)
  const change = (next: Partial<YamlBundle>) => { setBundle((current) => ({ ...current, ...next })); setNotice(''); setError('') }

  async function openFiles(files: File[]) {
    if (!files.length) return
    setError(''); setNotice('')
    try {
      const opened = await openBundle(files)
      if (opened.yaml === undefined) { change({ images: new Map([...bundle.images, ...opened.images]) }); setNotice(`${opened.images.size} picture(s) added`); return }
      if (unsaved.current && !window.confirm(REPLACE_YAML)) return
      unsaved.current = false
      change({ yaml: opened.yaml, name: opened.name!, images: opened.images })
      setNotices([]); setNotice('YAML opened')
    } catch (failure) { setError(errorText(failure)) }
  }
  async function openTemplate(file: File | undefined) {
    if (!file) return
    chosen.current = true
    setBusy(true); setError(''); setNotice('')
    try {
      if (!/\.(?:docx|dotx|docm|dotm)$/i.test(file.name)) throw new Error('Choose a Word template (.docx or .dotx).')
      if (file.size > DOCX_LIMIT) throw new Error('The template exceeds the 50 MB limit.')
      const next = { name: file.name, bytes: await file.arrayBuffer() }
      await describe(next, 'auto')
      setTemplate(next); setPlacement('auto'); setTableLook('auto'); setFront(null); setNotices([])
      await saveTemplate(next)
      setNotice('Template ready')
    } catch (failure) { setError(errorText(failure)) } finally { setBusy(false) }
  }
  async function removeTemplate() {
    chosen.current = true
    await forgetTemplate(); await describe(null, 'auto')
    setTemplate(null); setPlacement('auto'); setTableLook('auto'); setFront(null); setNotices([]); setNotice('Using the plain layout')
  }
  async function exportWord() {
    setBusy(true); setError(''); setNotice('')
    try {
      const word = readSource(bundle.yaml)
      const result = await renderWord({ ...word, images: new Map([...bundle.images, ...word.images]) }, template?.bytes ?? null, template?.name ?? 'template.docx', { placement, tableLook, frontMatter: includeFront })
      download(result.bytes, `${fileStem(bundle.name || word.title)}.docx`, DOCX_MIME)
      setNotices(result.notices); setNotice('Word document downloaded')
    } catch (failure) { setError(errorText(failure)) } finally { setBusy(false) }
  }
  async function saveYaml() {
    const name = fileStem(bundle.name || 'document')
    if (bundle.images.size) download(await zipBundle(bundle.yaml, bundle.images, name), `${name}.zip`, 'application/zip')
    else download(bundle.yaml, `${name}.yaml`, 'application/yaml;charset=utf-8')
    unsaved.current = false
    setNotice(bundle.images.size ? 'ZIP downloaded: the YAML and its pictures' : 'YAML downloaded')
  }

  return (
    <main className="workspace" aria-label="YAML to Word workspace">
      <section className="document-toolbar wy-toolbar" aria-label="YAML to Word actions">
        <div className="document-name">
          <label htmlFor="yw-name">File name</label>
          <div className="filename-field"><input id="yw-name" value={bundle.name} maxLength={120} autoComplete="off" spellCheck={false} onChange={(event) => change({ name: event.target.value })} /><span>.docx</span></div>
        </div>
        <div className="export-actions wy-actions">
          <button type="button" className="button secondary" disabled={busy} onClick={() => yamlInput.current?.click()}><FileInput size={16} aria-hidden="true" />Open YAML</button>
          <button type="button" className="button secondary" disabled={!bundle.yaml.trim()} onClick={() => void saveYaml()}><ArrowDownToLine size={16} aria-hidden="true" />{bundle.images.size ? 'Save ZIP' : 'Save YAML'}</button>
          <button type="button" className="button primary" disabled={busy || !check.word} onClick={() => void exportWord()}>
            {busy ? <LoaderCircle className="spin" size={16} aria-hidden="true" /> : <ArrowDownToLine size={16} aria-hidden="true" />}Download Word
          </button>
        </div>
        <input ref={yamlInput} className="visually-hidden" type="file" multiple accept=".yaml,.yml,.zip,.png,.jpg,.jpeg,.gif,.bmp,.tif,.tiff,.emf,.wmf" tabIndex={-1} aria-label="YAML file"
          onChange={(event) => { const files = [...(event.target.files ?? [])]; event.target.value = ''; void openFiles(files) }} />
        <input ref={templateInput} className="visually-hidden" type="file" accept=".docx,.dotx" tabIndex={-1} aria-label="Word template file"
          onChange={(event) => { const file = event.target.files?.[0]; event.target.value = ''; void openTemplate(file) }} />
      </section>

      <section className="wy-template" aria-label="Word template">
        <div className="wy-template-head">
          <FileText size={18} aria-hidden="true" />
          <div><strong>{template ? template.name : 'No template chosen: plain layout'}</strong>
            <p>{template ? `${info?.placement ?? ''} Remembered in this browser only.` : 'Choose your Word template to use its cover, styles, header, footer and tables.'}</p></div>
          <button type="button" className="button secondary" disabled={busy} onClick={() => templateInput.current?.click()}><Upload size={16} aria-hidden="true" />{template ? 'Change template' : 'Choose template'}</button>
          {template && <button type="button" className="icon-button danger" title="Remove template" aria-label="Remove template" disabled={busy} onClick={() => void removeTemplate()}><Trash2 size={17} aria-hidden="true" /></button>}
        </div>
        {template && info && <div className="wy-options" role="group" aria-label="Template options">
          <label>Content goes <select value={placement} onChange={(event) => { const next = event.target.value as Placement; setPlacement(next); setFront(null); void describe(template, next) }}>
            <option value="auto">where the template's sample text is</option><option value="append">after everything in the template</option><option value="replace">in place of all template text</option></select></label>
          <label>Tables <select value={tableLook} onChange={(event) => setTableLook(event.target.value)}>
            <option value="auto">Match the template automatically</option>{info.tableLooks.map((look) => <option key={look.id} value={look.id}>{look.label}</option>)}</select></label>
          {hasFront && <label><input type="checkbox" checked={includeFront} onChange={(event) => setFront(event.target.checked)} />Include {check.word?.apiCount ? 'the change log' : 'front_matter'} from the YAML</label>}
        </div>}
        {template && info && info.placeholders.length > 0 && <p className="wy-placeholders">Filled from the YAML: {info.placeholders.map((name) => <code key={name}>{`{{${name}}}`}</code>)}</p>}
      </section>

      <div className={`status-area wy-status ${problem ? 'has-error' : ''}`}>
        <div className="status-line" role="status" aria-live="polite">
          {busy ? <LoaderCircle size={14} className="spin" aria-hidden="true" /> : problem ? <CircleAlert size={14} aria-hidden="true" /> : <Check size={14} aria-hidden="true" />}
          <span>{busy ? 'Working' : problem ? 'Action required' : notice || 'YAML is valid'}</span>
        </div>
        {problem && <p className="error-message" role="alert">{problem}</p>}
      </div>
      <Notices title="Check in the Word document" notices={[...(missing.length ? [`Pictures not loaded: ${missing.join(', ')}. Use Open YAML to add the ZIP or the picture files.`] : []), ...notices]} />

      <section className="wy-editor" aria-label="YAML editor">
        <div className="pane-toolbar"><h2><Code2 size={16} aria-hidden="true" />YAML</h2></div>
        <textarea className="source-editor" aria-label="YAML source" value={bundle.yaml} wrap="off" spellCheck={false} autoCapitalize="off" autoCorrect="off" onChange={(event) => { unsaved.current = true; change({ yaml: event.target.value }) }} />
        <div className="editor-footer"><span>{!check.word ? '-' : check.word.apiCount ? `OpenAPI / ${check.word.apiCount} APIs` : counts}</span><span>{bundle.yaml.length.toLocaleString()} characters</span></div>
      </section>
    </main>
  )
}
