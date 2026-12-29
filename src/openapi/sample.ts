// Request and response samples: reads JSON as people type it in Word and lays it out in one fixed way.
import { Scalar } from 'yaml'

export const STATUS: Record<string, string> = { 200: 'OK', 201: 'Created', 202: 'Accepted', 204: 'No Content', 400: 'Bad Request', 401: 'Unauthorized', 403: 'Forbidden', 404: 'Not Found', 409: 'Conflict', 422: 'Unprocessable Entity', 429: 'Too Many Requests', 500: 'Internal Server Error', 502: 'Bad Gateway', 503: 'Service Unavailable' }

// A number whose spelling matters: 50.0, 250.50 or more digits than JavaScript can hold.
export class Num { text: string; constructor(text: string) { this.text = text } }
const number = (text: string) => (String(Number(text)) === text ? Number(text) : new Num(text))
export function numberNode(value: Num) {
  const [, fraction] = value.text.split('.')
  if (fraction === undefined) return new Scalar(BigInt(value.text))
  const node = new Scalar(Number(value.text))
  node.minFractionDigits = fraction.length
  return node
}
export const numberFromSource = (source: string | undefined) => (source && /^-?\d+(?:\.\d+)?$/.test(source) ? number(source) : undefined)

export function formatJson(value: unknown, indent = ''): string {
  if (value instanceof Num) return value.text
  const inner = `${indent}  `
  if (Array.isArray(value)) return value.length ? `[\n${value.map((entry) => inner + formatJson(entry, inner)).join(',\n')}\n${indent}]` : '[]'
  if (value && typeof value === 'object') {
    const entries = Object.entries(value)
    return entries.length ? `{\n${entries.map(([key, entry]) => `${inner}${JSON.stringify(key)}: ${formatJson(entry, inner)}`).join(',\n')}\n${indent}}` : '{}'
  }
  return JSON.stringify(value) ?? 'null'
}

// Reads JSON and repairs what is unambiguous: missing commas, unclosed lists or objects, curly quotes.
export function readJson(source: string): { value: unknown; repaired: boolean } {
  const text = source.replace(/[\u00a0\u200b-\u200f\ufeff]/g, (character) => (character === '\u00a0' ? ' ' : '')), quote = /["“”„]/
  let at = 0, repaired = false
  const fail = (): never => { throw new Error(`unexpected text near "${text.slice(Math.max(0, at - 15), at + 15).replace(/\s+/g, ' ').trim()}"`) }
  const space = () => { while (/\s/.test(text[at] ?? '')) at++ }
  const commas = () => { let found = false; for (space(); text[at] === ','; space()) { at++; found = true } return found }
  const string = () => {
    let result = ''
    for (at++; at < text.length && !quote.test(text[at]); at++) {
      if (text[at] === '\n') fail()
      if (text[at] !== '\\') { result += text[at]; continue }
      at++
      const plain = ({ n: '\n', t: '\t', r: '\r', b: '\b', f: '\f' } as Record<string, string>)[text[at]]
      if (text[at] === 'u') { result += String.fromCharCode(parseInt(text.slice(at + 1, at + 5), 16)); at += 4 } else result += plain ?? text[at]
    }
    if (at >= text.length) fail()
    at++
    return result
  }
  const isKey = () => { const start = at; if (!quote.test(text[at] ?? '')) return false; try { string(); space(); return text[at] === ':' } catch { return false } finally { at = start } }
  const value = (): unknown => {
    space()
    const character = text[at]
    if (character === '{') {
      at++
      const result: Record<string, unknown> = {}
      for (let first = true; ; first = false) {
        const comma = commas()
        if (text[at] === '}') { at++; return result }
        if (at >= text.length || text[at] === ']') { repaired = true; return result }
        if (!first && !comma) repaired = true
        if (!isKey()) fail()
        const key = string().trim()
        space(); at++
        result[key] = value()
      }
    }
    if (character === '[') {
      at++
      const result: unknown[] = []
      for (let first = true; ; first = false) {
        const comma = commas()
        if (text[at] === ']') { at++; return result }
        // "}" or the next "name": means the closing bracket was forgotten.
        if (at >= text.length || text[at] === '}' || isKey()) { repaired = true; return result }
        if (!first && !comma) repaired = true
        result.push(value())
      }
    }
    if (quote.test(character ?? '')) return string()
    const word = /^[^\s,}\]:]+/.exec(text.slice(at))?.[0] ?? fail()
    at += word.length
    if (/^-?\d+(?:\.\d+)?$/.test(word)) return number(word)
    if (/^-?\d+(?:\.\d+)?e[+-]?\d+$/i.test(word)) return Number(word)
    if (/^(?:true|false|null)$/i.test(word)) return JSON.parse(word.toLowerCase())
    return fail()
  }
  const result = value()
  space()
  while (/[}\]]/.test(text[at] ?? '')) { at++; space(); repaired = true }
  if (at < text.length && !/^[*.\s]+$/.test(text.slice(at))) fail()
  return { value: result, repaired }
}

export interface Sample { head: string[]; status?: string; json?: unknown; repaired?: boolean; broken?: string; rest: string }
export function readSample(source: string): Sample {
  const start = source.search(/[{[]\s*(?:["“{[}\]]|$)/m), before = start < 0 ? source : source.slice(0, start)
  const lines = before.split('\n').map((line) => line.replace(/^\s*[<>]\s+/, '').replace(/^\*\s*|\s*\*$/g, '').trim()).filter(Boolean)
    .map((line) => line.replace(/^HTTP\/([\d.]+)\s+(\d{3})\b.*$/i, (_, version: string, code: string) => `HTTP/${version} ${code} ${STATUS[code] ?? ''}`.trim()).replace(/application\/json/i, 'application/json'))
  const body = lines.findIndex((line) => line.startsWith('<')), head = body < 0 ? lines : lines.slice(0, body), status = lines.map((line) => /^HTTP\/[\d.]+ (\d{3})/.exec(line)?.[1]).find(Boolean)
  if (start < 0) return { head, status, rest: body < 0 ? '' : lines.slice(body).join('\n') }
  try { const { value, repaired } = readJson(source.slice(start)); return { head, status, json: value, repaired, rest: '' } } catch (failure) { return { head, status, broken: failure instanceof Error ? failure.message : 'invalid JSON', rest: source.slice(start) } }
}
export const layoutSample = (head: string[], body: string) => [head.join('\n'), body].filter(Boolean).join('\n\n')
// Any sample text in the fixed layout: request or status line, headers, blank line, indented JSON.
export function formatSample(source: string, fallback: string[] = []): string {
  const sample = readSample(source)
  return layoutSample(sample.head.length ? sample.head : fallback, sample.json === undefined ? sample.rest : formatJson(sample.json))
}
